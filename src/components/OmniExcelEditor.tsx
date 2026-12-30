import { useEffect, useMemo, useRef, useState } from 'react';
import {
  Activity,
  AlignCenter,
  AlignLeft,
  AlignRight,
  ArrowDownAZ,
  ArrowDownToLine,
  ArrowLeftRight,
  ArrowUpZA,
  BarChart3,
  Bold,
  BookOpen,
  Calculator,
  Code2,
  ClipboardCopy,
  ClipboardPaste,
  Columns3,
  Combine,
  CopyCheck,
  Crosshair,
  Database,
  Download,
  Eraser,
  FileJson,
  FileText,
  Filter,
  Flame,
  Grid2x2,
  Highlighter,
  Italic,
  Layers,
  ListChecks,
  Lock,
  MessageSquarePlus,
  Paintbrush,
  Pencil,
  Play,
  Plus,
  Presentation,
  Redo2,
  ScanText,
  Search,
  Sigma,
  Sparkles,
  Table2,
  TableProperties,
  Tag,
  Trash2,
  TrendingUp,
  Undo2,
  Unlock,
  Upload,
  WrapText,
  X,
  Zap,
} from 'lucide-react';
import { ExcelLiveChartCard, type ExcelChartType } from './ExcelLiveChartCard';
import {
  ExcelChartJsPanel,
  type ExcelChartPoint,
  type ExcelProChartKind,
} from './ExcelChartJsPanel';
import { isNativeTauriRuntime, saveNativeDocument } from '../services/nativeBridge';
import {
  colIndexToLetter,
  evaluateCellValue,
  expandRange,
  extractPrecedentRefs,
  gridToCsv,
  MERGED_EXCEL_FUNCTION_CATALOG,
  parseCellRef,
  RU_EXCEL_FUNCTION_ALIASES,
  solveGoalSeek,
  type CellGrid,
  type ExcelFunctionCategory,
  type GoalSeekResult,
  type NamedRangesMap,
} from '../utils/formulaEngine';
import {
  buildSpreadsheetBlob,
  parseXlsxBuffer,
  type ExcelSheetData,
  type SlideDocumentItem,
} from '../utils/openXmlCodecs';
import {
  computeDescriptiveStats,
  computeLinearRegressionReport,
  fuzzySearchItems,
} from '../utils/excelStatsDonor';
import { parseCsvAuto } from '../utils/mailMergeDonor';
import { ExcelEChartsBiModal } from './ExcelEChartsBiModal';
import { KatexFormula } from './KatexFormula';
import {
  MATH_CAS_PRESETS,
  solveMathCasExpression,
  type MathCasMode,
} from '../utils/mathCasDonor';
import {
  exportGridToXml,
  exportGridToYaml,
  parseStructuredDataToGrid,
} from '../utils/structuredDataDonor';
import { ExcelSqlQueryModal } from './ExcelSqlQueryModal';
import { ExcelPivotModal } from './ExcelPivotModal';
import { ExcelVirtual100kModal } from './ExcelVirtual100kModal';
import { recognizeImageOfflineOcr } from '../utils/offlineOcrDonor';
import { parseReceiptOrStatementToRows } from '../utils/receiptParser';
import type { DocumentCommandOp } from '../utils/aiDocumentActions';

export interface CellStyle {
  bold?: boolean;
  italic?: boolean;
  align?: 'left' | 'center' | 'right';
  bg?: string;
  color?: string;
  numFmt?: 'general' | 'rub' | 'percent' | 'decimal';
  border?: 'none' | 'all' | 'bottom-double' | 'outer';
  wrap?: boolean;
}

export interface ExcelWorkbookState {
  title: string;
  sheets: ExcelSheetData[];
  csv: string;
  stylesBySheet?: Record<string, Record<string, CellStyle>>;
  selectedCell?: string;
  selectedCellValue?: string;
}

interface OmniExcelEditorProps {
  initialTitle?: string;
  initialSheets?: ExcelSheetData[];
  incomingWorkbook?: {
    id: string;
    title: string;
    sheets: ExcelSheetData[];
    stylesBySheet?: Record<string, Record<string, CellStyle>>;
  } | null;
  onConsumeIncoming?: () => void;
  incomingFormula?: { id: string; formula: string } | null;
  onConsumeFormula?: () => void;
  incomingTableRows?: { id: string; rows: string[][]; sheetName?: string } | null;
  onConsumeTableRows?: () => void;
  incomingCommands?: { id: string; ops: DocumentCommandOp[] } | null;
  onConsumeCommands?: () => void;
  onOpenProToolkit?: () => void;
  onAskAiAboutCell?: (prompt: string) => void;
  onSendTableToWord?: (htmlTable: string) => void;
  onSendKpiToSlides?: (slide: SlideDocumentItem) => void;
  onSendChartImageToSlides?: (pngDataUrl: string, title: string) => void;
  onChangeState: (state: ExcelWorkbookState) => void;
  onNotify: (msg: string) => void;
}

type ExcelRibbonTab = 'Файл' | 'Главная' | 'Вставка' | 'Формулы и Данные' | 'Вид';

const FILL_SWATCHES = ['#FFFFFF', '#EFF6FF', '#ECFDF5', '#FEF9C3', '#FEE2E2', '#F3E8FF'];
const TEXT_SWATCHES = ['#1E2430', '#185ABD', '#107C41', '#B91C1C', '#6D28D9'];

const INITIAL_SHEETS: ExcelSheetData[] = [
  {
    id: 'sheet-budget',
    name: 'Бюджет и KPI',
    grid: {
      A1: 'Статья расходов',
      B1: 'Категория',
      C1: 'План (₽)',
      D1: 'Факт (₽)',
      E1: 'Отклонение',
      F1: 'Статус',
      A2: 'Сервер и хранение',
      B2: 'Инфраструктура',
      C2: '18500',
      D2: '16200',
      E2: '=C2-D2',
      F2: '=IF(E2>=0, "В бюджете", "Перерасход")',
      A3: 'Разработка Rust/Tauri',
      B3: 'Инженерия',
      C3: '120000',
      D3: '115000',
      E3: '=C3-D3',
      F3: '=IF(E3>=0, "В бюджете", "Перерасход")',
      A4: 'Тестирование Android',
      B4: 'QA',
      C4: '35000',
      D4: '38400',
      E4: '=C4-D4',
      F4: '=IF(E4>=0, "В бюджете", "Перерасход")',
      A5: 'Дизайн и шрифты',
      B5: 'UX',
      C5: '28000',
      D5: '24500',
      E5: '=C5-D5',
      F5: '=IF(E5>=0, "В бюджете", "Перерасход")',
      A6: 'Резервный фонд',
      B6: 'Резерв',
      C6: '25000',
      D6: '12000',
      E6: '=C6-D6',
      F6: '=IF(E6>=0, "В бюджете", "Перерасход")',
      A7: 'ИТОГО',
      B7: '=COUNTA(A2:A6)',
      C7: '=SUM(C2:C6)',
      D7: '=SUM(D2:D6)',
      E7: '=SUM(E2:E6)',
      F7: '=IF(E7>=0, "Экономия", "Дефицит")',
      A8: 'Среднее значение',
      C8: '=ROUND(AVERAGE(C2:C6), 0)',
      D8: '=ROUND(AVERAGE(D2:D6), 0)',
      E8: '=MEDIAN(E2:E6)',
      F8: '=TODAY()',
    },
  },
  {
    id: 'sheet-sales',
    name: 'Продажи Q4',
    grid: {
      A1: 'Регион',
      B1: 'Сделок',
      C1: 'Выручка',
      D1: 'Средний чек',
      A2: 'Москва',
      B2: '42',
      C2: '840000',
      D2: '=ROUND(C2/B2, 0)',
      A3: 'Санкт-Петербург',
      B3: '28',
      C3: '518000',
      D3: '=ROUND(C3/B3, 0)',
      A4: 'Казань',
      B4: '19',
      C4: '323000',
      D4: '=ROUND(C4/B4, 0)',
      A5: 'Екатеринбург',
      B5: '24',
      C5: '432000',
      D5: '=ROUND(C5/B5, 0)',
      A6: 'ИТОГО',
      B6: '=SUM(B2:B5)',
      C6: '=SUM(C2:C5)',
      D6: '=ROUND(AVERAGE(D2:D5), 0)',
    },
  },
];

const INITIAL_STYLES: Record<string, Record<string, CellStyle>> = {
  'sheet-budget': {
    A1: { bold: true, bg: '#F1F5F9' },
    B1: { bold: true, bg: '#F1F5F9' },
    C1: { bold: true, bg: '#F1F5F9', align: 'right' },
    D1: { bold: true, bg: '#F1F5F9', align: 'right' },
    E1: { bold: true, bg: '#F1F5F9', align: 'right' },
    F1: { bold: true, bg: '#F1F5F9' },
    C2: { numFmt: 'rub', align: 'right' },
    D2: { numFmt: 'rub', align: 'right' },
    E2: { numFmt: 'rub', align: 'right' },
    C3: { numFmt: 'rub', align: 'right' },
    D3: { numFmt: 'rub', align: 'right' },
    E3: { numFmt: 'rub', align: 'right' },
    C4: { numFmt: 'rub', align: 'right' },
    D4: { numFmt: 'rub', align: 'right' },
    E4: { numFmt: 'rub', align: 'right' },
    C5: { numFmt: 'rub', align: 'right' },
    D5: { numFmt: 'rub', align: 'right' },
    E5: { numFmt: 'rub', align: 'right' },
    C6: { numFmt: 'rub', align: 'right' },
    D6: { numFmt: 'rub', align: 'right' },
    E6: { numFmt: 'rub', align: 'right' },
    A7: { bold: true, bg: '#ECFDF5' },
    B7: { bold: true, bg: '#ECFDF5', align: 'right' },
    C7: { bold: true, bg: '#ECFDF5', color: '#107C41', numFmt: 'rub', align: 'right' },
    D7: { bold: true, bg: '#ECFDF5', color: '#107C41', numFmt: 'rub', align: 'right' },
    E7: { bold: true, bg: '#ECFDF5', color: '#107C41', numFmt: 'rub', align: 'right' },
    F7: { bold: true, bg: '#ECFDF5', color: '#107C41' },
  },
};

function formatNumberValue(val: string, fmt?: CellStyle['numFmt']): string {
  if (!val || val.startsWith('#')) return val;
  const num = Number(val);
  if (Number.isNaN(num)) return val;
  if (fmt === 'rub') return `${num.toLocaleString('ru-RU')} ₽`;
  if (fmt === 'percent') return `${num}%`;
  if (fmt === 'decimal') return num.toLocaleString('ru-RU', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  return val;
}

function triggerDownload(blob: Blob, filename: string) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

function shiftFormulaRowRefs(formula: string, deltaRow: number): string {
  if (!formula.startsWith('=')) return formula;
  return formula.replace(/\b([A-Z]+)(\d+)\b/gi, (_m, col: string, rowStr: string) => {
    const nextRow = Math.max(1, Number(rowStr) + deltaRow);
    return `${col.toUpperCase()}${nextRow}`;
  });
}

const STORAGE_KEY_EXCEL = 'omnioffice_pro_excel_v3';

export function OmniExcelEditor({
  initialTitle = 'Бюджет_и_KPI.xlsx',
  initialSheets,
  incomingWorkbook,
  onConsumeIncoming,
  incomingFormula,
  onConsumeFormula,
  incomingTableRows,
  onConsumeTableRows,
  incomingCommands,
  onConsumeCommands,
  onOpenProToolkit,
  onAskAiAboutCell,
  onSendTableToWord,
  onSendKpiToSlides,
  onSendChartImageToSlides,
  onChangeState,
  onNotify,
}: OmniExcelEditorProps) {
  const savedExcel = useMemo(() => {
    try {
      const raw = localStorage.getItem(STORAGE_KEY_EXCEL);
      if (!raw) return null;
      return JSON.parse(raw) as {
        title?: string;
        sheets?: ExcelSheetData[];
        stylesBySheet?: Record<string, Record<string, CellStyle>>;
        colWidths?: Record<number, number>;
        protectedSheets?: Record<string, boolean>;
      };
    } catch {
      return null;
    }
  }, []);

  const [ribbonTab, setRibbonTab] = useState<ExcelRibbonTab>('Главная');
  const [title, setTitle] = useState(savedExcel?.title || initialTitle);
  const [sheets, setSheets] = useState<ExcelSheetData[]>(
    initialSheets && initialSheets.length > 0
      ? initialSheets
      : savedExcel?.sheets && savedExcel.sheets.length > 0
        ? savedExcel.sheets
        : INITIAL_SHEETS
  );
  const [activeSheetId, setActiveSheetId] = useState<string>(
    (initialSheets && initialSheets[0]?.id) ||
      (savedExcel?.sheets && savedExcel.sheets[0]?.id) ||
      INITIAL_SHEETS[0].id
  );
  const [stylesBySheet, setStylesBySheet] = useState<Record<string, Record<string, CellStyle>>>(
    savedExcel?.stylesBySheet || INITIAL_STYLES
  );
  const [colWidths, setColWidths] = useState<Record<number, number>>(savedExcel?.colWidths || {});

  const [rows, setRows] = useState(20);
  const [cols, setCols] = useState(8);
  const [selectedCell, setSelectedCell] = useState('C7');
  const [rangeAnchor, setRangeAnchor] = useState<string | null>(null);
  const [filterQuery, setFilterQuery] = useState('');
  const [freezeHeader, setFreezeHeader] = useState(true);
  const [freezeFirstCol, setFreezeFirstCol] = useState(false);
  const [showGridlines, setShowGridlines] = useState(true);
  const [conditionalFmt, setConditionalFmt] = useState(true);
  const [heatMapMode, setHeatMapMode] = useState(false);
  const [showDataBars, setShowDataBars] = useState(false);
  const [showFormulasMode, setShowFormulasMode] = useState(false);
  const [showFormulaLibrary, setShowFormulaLibrary] = useState(false);
  const [formulaSearch, setFormulaSearch] = useState('');
  const [formulaCategory, setFormulaCategory] = useState<'Все' | ExcelFunctionCategory>('Все');
  const [showNamedRanges, setShowNamedRanges] = useState(false);
  const [namedRanges, setNamedRanges] = useState<NamedRangesMap>({
    Бюджет: 'C2:C6',
    Факт: 'D2:D6',
  });
  const [newRangeName, setNewRangeName] = useState('');
  const [newRangeRef, setNewRangeRef] = useState('');
  const [showFindBar, setShowFindBar] = useState(false);
  const [findQuery, setFindQuery] = useState('');
  const [replaceQuery, setReplaceQuery] = useState('');
  const [showChart, setShowChart] = useState(false);
  const [chartType, setChartType] = useState<ExcelChartType>('bar');
  const [proChartKind, setProChartKind] = useState<ExcelProChartKind>('bar');
  const [renamingSheetId, setRenamingSheetId] = useState<string | null>(null);
  const [renameDraft, setRenameDraft] = useState('');
  const [undoStack, setUndoStack] = useState<ExcelSheetData[][]>([]);
  const [redoStack, setRedoStack] = useState<ExcelSheetData[][]>([]);
  const [showPivotModal, setShowPivotModal] = useState(false);
  const [pivotGroupCol, setPivotGroupCol] = useState(1);
  const [pivotValueCol, setPivotValueCol] = useState(2);
  const [pivotAgg, setPivotAgg] = useState<'SUM' | 'AVERAGE' | 'COUNT' | 'MIN' | 'MAX'>('SUM');
  const [showGoalSeekModal, setShowGoalSeekModal] = useState(false);
  const [goalTargetCell, setGoalTargetCell] = useState('C7');
  const [goalTargetVal, setGoalTargetVal] = useState('250000');
  const [goalChangingCell, setGoalChangingCell] = useState('C3');
  const [goalResult, setGoalResult] = useState<GoalSeekResult | null>(null);
  const [showStatsModal, setShowStatsModal] = useState(false);
  const [statsColX, setStatsColX] = useState(2);
  const [statsColY, setStatsColY] = useState(3);
  const [statsExcludeTotals, setStatsExcludeTotals] = useState(true);
  const [showBiModal, setShowBiModal] = useState(false);
  const [showCasModal, setShowCasModal] = useState(false);
  const [casExpr, setCasExpr] = useState('det([[4, 2, 1], [0, 3, -1], [2, 1, 5]])');
  const [casMode, setCasMode] = useState<MathCasMode>('evaluate');
  const [casVar, setCasVar] = useState('x');
  const [showSqlModal, setShowSqlModal] = useState(false);
  const [showPivotBuilderModal, setShowPivotBuilderModal] = useState(false);
  const [showVirtual100kModal, setShowVirtual100kModal] = useState(false);
  const [cellNotes, setCellNotes] = useState<Record<string, string>>({});
  const [showNoteEditor, setShowNoteEditor] = useState(false);
  const [noteDraft, setNoteDraft] = useState('');
  const [highlightPrecedents, setHighlightPrecedents] = useState(true);
  const [showSparklines, setShowSparklines] = useState(false);
  const [columnValidations, setColumnValidations] = useState<Record<string, string[]>>({
    'sheet-budget:B': ['Инфраструктура', 'Инженерия', 'QA', 'UX', 'Резерв', 'Маркетинг'],
  });
  const [showValidationBar, setShowValidationBar] = useState(false);
  const [validationDraft, setValidationDraft] = useState('');
  const [protectedSheets, setProtectedSheets] = useState<Record<string, boolean>>(
    savedExcel?.protectedSheets || {}
  );
  const [showTextToColsBar, setShowTextToColsBar] = useState(false);
  const [splitDelimiter, setSplitDelimiter] = useState(',');
  const [mergedRangesBySheet, setMergedRangesBySheet] = useState<
    Record<string, Array<{ start: string; end: string }>>
  >({});
  const [formatPainterStyle, setFormatPainterStyle] = useState<CellStyle | null>(null);
  const [copiedCellData, setCopiedCellData] = useState<{ raw: string; computed: string } | null>(null);
  const [highlightDuplicates, setHighlightDuplicates] = useState(false);
  const [showScenariosBar, setShowScenariosBar] = useState(false);
  const [scenarios, setScenarios] = useState<Array<{ id: string; name: string; grid: CellGrid }>>([]);
  const [scenarioNameDraft, setScenarioNameDraft] = useState('');
  const [showMacrosBar, setShowMacrosBar] = useState(false);

  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const receiptInputRef = useRef<HTMLInputElement | null>(null);
  const [isScanningReceipt, setIsScanningReceipt] = useState(false);

  const activeSheet = useMemo(
    () => sheets.find((s) => s.id === activeSheetId) || sheets[0],
    [sheets, activeSheetId]
  );
  const grid = activeSheet.grid;
  const gridEvalMemo = useMemo(() => new Map<string, string>(), [grid, namedRanges]);
  const sheetStyles = stylesBySheet[activeSheet.id] || {};
  const activeStyle = sheetStyles[selectedCell] || {};
  const isActiveSheetProtected = Boolean(protectedSheets[activeSheet.id]);

  // Sync changes upstream + auto-persist workbook and styles to localStorage
  useEffect(() => {
    onChangeState({
      title,
      sheets,
      csv: gridToCsv(grid, rows, cols),
      stylesBySheet,
      selectedCell,
      selectedCellValue: evaluateCellValue(selectedCell, grid, new Set(), namedRanges, gridEvalMemo),
    });
    try {
      localStorage.setItem(
        STORAGE_KEY_EXCEL,
        JSON.stringify({ title, sheets, stylesBySheet, colWidths, protectedSheets })
      );
    } catch {
      // ignore storage quota
    }
  }, [title, sheets, grid, rows, cols, stylesBySheet, colWidths, protectedSheets, selectedCell, namedRanges, gridEvalMemo, onChangeState]);

  // Apply incoming workbook
  useEffect(() => {
    if (!incomingWorkbook) return;
    setTitle(incomingWorkbook.title.endsWith('.xlsx') ? incomingWorkbook.title : `${incomingWorkbook.title}.xlsx`);
    setSheets(incomingWorkbook.sheets);
    setActiveSheetId(incomingWorkbook.sheets[0]?.id || 'sheet-1');
    if (incomingWorkbook.stylesBySheet) {
      setStylesBySheet(incomingWorkbook.stylesBySheet);
    }
    onConsumeIncoming?.();
  }, [incomingWorkbook, onConsumeIncoming]);

  // Apply AI-generated formula into active cell
  useEffect(() => {
    if (!incomingFormula) return;
    setSheets((prev) =>
      prev.map((sh) =>
        sh.id === activeSheet.id
          ? { ...sh, grid: { ...sh.grid, [selectedCell]: incomingFormula.formula } }
          : sh
      )
    );
    onConsumeFormula?.();
  }, [incomingFormula, activeSheet.id, selectedCell, onConsumeFormula]);

  // Apply AI-generated table rows as a new sheet or active sheet fill
  useEffect(() => {
    if (!incomingTableRows || incomingTableRows.rows.length === 0) return;
    const newGrid: CellGrid = {};
    incomingTableRows.rows.forEach((rowCells, rIdx) => {
      rowCells.forEach((val, cIdx) => {
        newGrid[`${colIndexToLetter(cIdx)}${rIdx + 1}`] = val;
      });
    });
    const newSheetId = `ai-table-${Date.now()}`;
    const newSheet: ExcelSheetData = {
      id: newSheetId,
      name: incomingTableRows.sheetName || `ИИ-таблица ${sheets.length + 1}`,
      grid: newGrid,
    };
    setSheets((prev) => [...prev, newSheet]);
    setActiveSheetId(newSheetId);
    onConsumeTableRows?.();
  }, [incomingTableRows, onConsumeTableRows]);

  // Execute batch AI & Voice direct spreadsheet commands
  useEffect(() => {
    if (!incomingCommands || incomingCommands.ops.length === 0) return;
    let nextActiveId = activeSheet.id;
    let nextSelectedCell = selectedCell;
    let nextSheets = sheets.map((s) => ({ ...s, grid: { ...s.grid } }));
    let sheetsMutated = false;
    let maxNeededRows = rows;

    for (const op of incomingCommands.ops) {
      if (op.type === 'excel_set_cells') {
        const targetIdx = op.sheetName
          ? nextSheets.findIndex((s) => s.name.toLowerCase() === op.sheetName!.toLowerCase())
          : nextSheets.findIndex((s) => s.id === nextActiveId);
        const idx = targetIdx >= 0 ? targetIdx : 0;
        if (nextSheets[idx]) {
          nextSheets[idx] = {
            ...nextSheets[idx],
            grid: { ...nextSheets[idx].grid, ...op.updates },
          };
          sheetsMutated = true;
        }
      } else if (op.type === 'excel_set_active_cell') {
        const idx = nextSheets.findIndex((s) => s.id === nextActiveId);
        const targetIdx = idx >= 0 ? idx : 0;
        const targetRef = (op.cell || nextSelectedCell || 'B2').toUpperCase();
        if (nextSheets[targetIdx]) {
          nextSheets[targetIdx] = {
            ...nextSheets[targetIdx],
            grid: { ...nextSheets[targetIdx].grid, [targetRef]: op.value },
          };
          nextSelectedCell = targetRef;
          sheetsMutated = true;
        }
      } else if (op.type === 'excel_select_cell') {
        const cmd = op.cell.toUpperCase();
        const curParsed = parseCellRef(nextSelectedCell) || { col: 0, row: 1 };
        if (cmd === 'UP') {
          nextSelectedCell = `${colIndexToLetter(curParsed.col)}${Math.max(1, curParsed.row - 1)}`;
        } else if (cmd === 'DOWN') {
          nextSelectedCell = `${colIndexToLetter(curParsed.col)}${Math.min(rows, curParsed.row + 1)}`;
        } else if (cmd === 'LEFT') {
          nextSelectedCell = `${colIndexToLetter(Math.max(0, curParsed.col - 1))}${curParsed.row}`;
        } else if (cmd === 'RIGHT') {
          nextSelectedCell = `${colIndexToLetter(Math.min(cols - 1, curParsed.col + 1))}${curParsed.row}`;
        } else {
          const parsed = parseCellRef(cmd);
          if (parsed) {
            if (parsed.row > maxNeededRows) maxNeededRows = Math.min(200, parsed.row + 2);
            nextSelectedCell = cmd;
          }
        }
      } else if (op.type === 'excel_select_sheet') {
        const q = op.sheetName.trim().toLowerCase();
        const exact = nextSheets.find((s) => s.name.toLowerCase() === q);
        const partial = exact || nextSheets.find((s) => s.name.toLowerCase().includes(q));
        if (partial) {
          nextActiveId = partial.id;
        }
      } else if (op.type === 'excel_delete_sheet') {
        if (nextSheets.length > 1) {
          const q = op.sheetName?.trim().toLowerCase();
          const target = q
            ? nextSheets.find((s) => s.name.toLowerCase() === q || s.name.toLowerCase().includes(q))
            : nextSheets.find((s) => s.id === nextActiveId);
          if (target) {
            nextSheets = nextSheets.filter((s) => s.id !== target.id);
            if (nextActiveId === target.id && nextSheets[0]) {
              nextActiveId = nextSheets[0].id;
            }
            sheetsMutated = true;
          }
        }
      } else if (op.type === 'excel_open_chart') {
        setShowChart(true);
        setChartType(op.chartType === 'pie' ? 'donut' : op.chartType);
        setProChartKind(op.chartType === 'pie' ? 'doughnut' : op.chartType);
      } else if (op.type === 'excel_rename_sheet') {
        const targetIdx = op.targetSheetName
          ? nextSheets.findIndex((s) => s.name.toLowerCase() === op.targetSheetName!.toLowerCase())
          : nextSheets.findIndex((s) => s.id === nextActiveId);
        const idx = targetIdx >= 0 ? targetIdx : 0;
        if (nextSheets[idx]) {
          nextSheets[idx] = { ...nextSheets[idx], name: op.name };
          sheetsMutated = true;
        }
      } else if (op.type === 'excel_add_sheet') {
        const newGrid: CellGrid = {};
        op.rows.forEach((rowCells, rIdx) => {
          rowCells.forEach((val, cIdx) => {
            if (val !== '') {
              newGrid[`${colIndexToLetter(cIdx)}${rIdx + 1}`] = val;
            }
          });
        });
        const newId = `ai-sheet-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;
        nextSheets = [...nextSheets, { id: newId, name: op.name, grid: newGrid }];
        nextActiveId = newId;
        sheetsMutated = true;
        if (op.rows.length > maxNeededRows) {
          maxNeededRows = Math.min(200, op.rows.length + 2);
        }
      } else if (op.type === 'excel_sort_active') {
        const idx = nextSheets.findIndex((s) => s.id === nextActiveId);
        const target = nextSheets[idx >= 0 ? idx : 0];
        if (target) {
          const rowNums = new Set<number>();
          for (const ref of Object.keys(target.grid)) {
            const p = parseCellRef(ref);
            if (p && p.row >= 2) rowNums.add(p.row);
          }
          const sortedRows = Array.from(rowNums)
            .sort((a, b) => a - b)
            .map((r) => {
              const rowCells: Record<number, string> = {};
              for (let c = 0; c < 18; c += 1) {
                const val = target.grid[`${colIndexToLetter(c)}${r}`];
                if (val !== undefined) rowCells[c] = val;
              }
              return rowCells;
            })
            .sort((ra, rb) => {
              const va = ra[op.colIndex] ?? '';
              const vb = rb[op.colIndex] ?? '';
              const na = Number(va.replace(/[\s₽$€%]/g, '').replace(',', '.'));
              const nb = Number(vb.replace(/[\s₽$€%]/g, '').replace(',', '.'));
              const cmp =
                Number.isFinite(na) && Number.isFinite(nb) && va !== '' && vb !== ''
                  ? na - nb
                  : va.localeCompare(vb, 'ru');
              return op.direction === 'desc' ? -cmp : cmp;
            });
          const rebuilt: CellGrid = {};
          for (const [ref, val] of Object.entries(target.grid)) {
            const p = parseCellRef(ref);
            if (p && p.row === 1) rebuilt[ref] = val;
          }
          sortedRows.forEach((rowCells, i) => {
            const r = i + 2;
            for (const [cStr, val] of Object.entries(rowCells)) {
              rebuilt[`${colIndexToLetter(Number(cStr))}${r}`] = val;
            }
          });
          nextSheets[idx >= 0 ? idx : 0] = { ...target, grid: rebuilt };
          sheetsMutated = true;
        }
      }
    }

    if (sheetsMutated) {
      setUndoStack((u) => [...u.slice(-19), sheets]);
      setSheets(nextSheets);
    }
    if (maxNeededRows > rows) {
      setRows(maxNeededRows);
    }
    if (nextActiveId !== activeSheet.id) {
      setActiveSheetId(nextActiveId);
    }
    if (nextSelectedCell !== selectedCell) {
      setSelectedCell(nextSelectedCell);
      setRangeAnchor(null);
    }
    onConsumeCommands?.();
  }, [incomingCommands, sheets, rows, cols, activeSheet.id, selectedCell, onConsumeCommands]);

  const collectActiveSheetRecords = (): Array<Record<string, string>> => {
    const headers: string[] = [];
    for (let c = 0; c < cols; c += 1) {
      headers.push(
        evaluateCellValue(`${colIndexToLetter(c)}1`, grid, new Set(), namedRanges) || colIndexToLetter(c)
      );
    }
    const records: Array<Record<string, string>> = [];
    for (let r = 2; r <= rows; r += 1) {
      const obj: Record<string, string> = {};
      let hasData = false;
      for (let c = 0; c < cols; c += 1) {
        const val = evaluateCellValue(`${colIndexToLetter(c)}${r}`, grid, new Set(), namedRanges);
        if (val.trim()) hasData = true;
        obj[headers[c]] = val;
      }
      if (hasData) records.push(obj);
    }
    return records;
  };

  const handleExportJson = () => {
    const records = collectActiveSheetRecords();
    const blob = new Blob([JSON.stringify({ sheet: activeSheet.name, rows: records }, null, 2)], {
      type: 'application/json;charset=utf-8',
    });
    triggerDownload(blob, `${title.replace(/\.xlsx$/i, '')}.json`);
    onNotify('Активный лист экспортирован в JSON.');
  };

  const handleExportYaml = () => {
    const records = collectActiveSheetRecords();
    const yamlText = exportGridToYaml(activeSheet.name, records);
    const blob = new Blob([yamlText], { type: 'text/yaml;charset=utf-8' });
    triggerDownload(blob, `${title.replace(/\.xlsx$/i, '')}.yaml`);
    onNotify('Активный лист экспортирован в YAML (js-yaml).');
  };

  const handleExportXml = () => {
    const records = collectActiveSheetRecords();
    const xmlText = exportGridToXml(activeSheet.name, records);
    const blob = new Blob([xmlText], { type: 'application/xml;charset=utf-8' });
    triggerDownload(blob, `${title.replace(/\.xlsx$/i, '')}.xml`);
    onNotify('Активный лист экспортирован в XML (fast-xml-parser).');
  };

  const filteredFormulaCatalog = useMemo(() => {
    const byCategory =
      formulaCategory === 'Все'
        ? MERGED_EXCEL_FUNCTION_CATALOG
        : MERGED_EXCEL_FUNCTION_CATALOG.filter((fn) => fn.category === formulaCategory);
    const rawQ = formulaSearch.trim();
    if (!rawQ) return byCategory;
    const q = rawQ.toLowerCase();
    const mappedRu = RU_EXCEL_FUNCTION_ALIASES[rawQ.toUpperCase()]?.toLowerCase();

    const exactMatches = byCategory.filter(
      (fn) =>
        fn.name.toLowerCase().includes(q) ||
        (fn.ruAlias ? fn.ruAlias.toLowerCase().includes(q) : false) ||
        (mappedRu ? fn.name.toLowerCase() === mappedRu : false) ||
        fn.description.toLowerCase().includes(q) ||
        fn.signature.toLowerCase().includes(q)
    );

    // Typo-tolerant Fuzzy Search powered by open-source Fuse.js
    const fuzzyMatches = fuzzySearchItems(
      byCategory,
      rawQ,
      ['name', 'ruAlias', 'signature', 'description'],
      0.4
    );

    const seen = new Set<string>();
    const combined: typeof byCategory = [];
    for (const item of [...exactMatches, ...fuzzyMatches]) {
      if (!seen.has(item.name)) {
        seen.add(item.name);
        combined.push(item);
      }
    }
    return combined;
  }, [formulaSearch, formulaCategory]);

  const analysisToolPak = useMemo(() => {
    const extractNumericCol = (colIdx: number): number[] => {
      const colL = colIndexToLetter(colIdx);
      const nums: number[] = [];
      for (let r = 2; r <= rows; r += 1) {
        if (statsExcludeTotals) {
          const labelA = (grid[`A${r}`] || '').trim().toLowerCase();
          if (labelA.startsWith('итого') || labelA.startsWith('всего') || labelA.startsWith('total')) {
            continue;
          }
        }
        const raw = grid[`${colL}${r}`];
        if (!raw || !raw.trim()) continue;
        const evalText = evaluateCellValue(`${colL}${r}`, grid, new Set(), namedRanges);
        const cleaned = evalText.replace(/\s+/g, '').replace('%', '').replace(',', '.');
        const n = Number(cleaned);
        if (Number.isFinite(n)) nums.push(n);
      }
      return nums;
    };

    const xNums = extractNumericCol(statsColX);
    const yNums = extractNumericCol(statsColY);
    return {
      xNums,
      yNums,
      statsX: computeDescriptiveStats(xNums),
      regression: computeLinearRegressionReport(xNums, yNums),
    };
  }, [grid, namedRanges, rows, statsColX, statsColY, statsExcludeTotals]);

  // Keyboard shortcuts: Ctrl+H Find & Replace, Ctrl+` Show Formulas
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey) && e.key === '`') {
        e.preventDefault();
        setShowFormulasMode((v) => !v);
      } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'd') {
        e.preventDefault();
        handleCopyAboveDown();
      }
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  });

  const startResizeColumn = (colIdx: number, startX: number) => {
    const initialW = colWidths[colIdx] || 130;
    const onMove = (ev: MouseEvent) => {
      const nextW = Math.max(76, Math.min(360, initialW + (ev.clientX - startX)));
      setColWidths((prev) => ({ ...prev, [colIdx]: nextW }));
    };
    const onUp = () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
    };
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
  };

  const handleFindReplaceExcel = () => {
    if (!findQuery.trim()) return;
    const needle = findQuery.trim().toLowerCase();
    let replaced = 0;
    mutateGrid((prev) => {
      const next = { ...prev };
      for (const [k, v] of Object.entries(next)) {
        if (v.toLowerCase().includes(needle)) {
          const re = new RegExp(findQuery.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'gi');
          next[k] = v.replace(re, replaceQuery);
          replaced += 1;
        }
      }
      return next;
    });
    onNotify(replaced > 0 ? `Заменено ячеек: ${replaced}.` : `Совпадений для «${findQuery}» не найдено.`);
  };

  const handleRemoveDuplicateRows = () => {
    const seen = new Set<string>();
    const keptRows: string[][] = [];
    let removed = 0;
    for (let r = 2; r <= rows; r += 1) {
      const vals = Array.from({ length: cols }, (_, c) => grid[`${colIndexToLetter(c)}${r}`] ?? '');
      if (vals.every((v) => v.trim() === '')) continue;
      const key = vals.map((v) => v.trim().toLowerCase()).join('|');
      if (seen.has(key)) {
        removed += 1;
      } else {
        seen.add(key);
        keptRows.push(vals);
      }
    }
    if (removed === 0) {
      onNotify('Дублирующиеся строки не найдены.');
      return;
    }
    mutateGrid((prev) => {
      const next: CellGrid = {};
      for (let c = 0; c < cols; c += 1) {
        const hdr = `${colIndexToLetter(c)}1`;
        if (prev[hdr]) next[hdr] = prev[hdr];
      }
      keptRows.forEach((vals, idx) => {
        vals.forEach((val, c) => {
          if (val) next[`${colIndexToLetter(c)}${idx + 2}`] = val;
        });
      });
      return next;
    });
    onNotify(`Удалено дублирующихся строк: ${removed}.`);
  };

  const handleGeneratePivotSheet = () => {
    const groups = new Map<string, { count: number; sumC: number; sumD: number }>();
    for (let r = 2; r <= rows; r += 1) {
      const cat = evaluateCellValue(`B${r}`, grid).trim() || evaluateCellValue(`A${r}`, grid).trim();
      const labelA = evaluateCellValue(`A${r}`, grid).trim();
      if (!cat || /^ИТОГО|Среднее/i.test(labelA)) continue;
      const valC = Number(evaluateCellValue(`C${r}`, grid)) || 0;
      const valD = Number(evaluateCellValue(`D${r}`, grid)) || 0;
      const cur = groups.get(cat) || { count: 0, sumC: 0, sumD: 0 };
      cur.count += 1;
      cur.sumC += valC;
      cur.sumD += valD;
      groups.set(cat, cur);
    }
    if (groups.size === 0) {
      onNotify('Недостаточно данных в столбцах A–D для построения сводной таблицы.');
      return;
    }
    const pivotGrid: CellGrid = {
      A1: 'Категория (Сводная)',
      B1: 'Кол-во строк',
      C1: 'Сумма План (C)',
      D1: 'Сумма Факт (D)',
      E1: 'Разница',
    };
    const pivotStyles: Record<string, CellStyle> = {
      A1: { bold: true, bg: '#F1F5F9' },
      B1: { bold: true, bg: '#F1F5F9', align: 'right' },
      C1: { bold: true, bg: '#F1F5F9', align: 'right' },
      D1: { bold: true, bg: '#F1F5F9', align: 'right' },
      E1: { bold: true, bg: '#F1F5F9', align: 'right' },
    };
    let r = 2;
    for (const [cat, agg] of groups.entries()) {
      pivotGrid[`A${r}`] = cat;
      pivotGrid[`B${r}`] = String(agg.count);
      pivotGrid[`C${r}`] = String(agg.sumC);
      pivotGrid[`D${r}`] = String(agg.sumD);
      pivotGrid[`E${r}`] = `=C${r}-D${r}`;
      pivotStyles[`C${r}`] = { numFmt: 'rub', align: 'right' };
      pivotStyles[`D${r}`] = { numFmt: 'rub', align: 'right' };
      pivotStyles[`E${r}`] = { numFmt: 'rub', align: 'right' };
      r += 1;
    }
    pivotGrid[`A${r}`] = 'ИТОГО ПО СВОДНОЙ';
    pivotGrid[`B${r}`] = `=SUM(B2:B${r - 1})`;
    pivotGrid[`C${r}`] = `=SUM(C2:C${r - 1})`;
    pivotGrid[`D${r}`] = `=SUM(D2:D${r - 1})`;
    pivotGrid[`E${r}`] = `=SUM(E2:E${r - 1})`;
    pivotStyles[`A${r}`] = { bold: true, bg: '#ECFDF5' };
    pivotStyles[`B${r}`] = { bold: true, bg: '#ECFDF5', align: 'right' };
    pivotStyles[`C${r}`] = { bold: true, bg: '#ECFDF5', color: '#107C41', numFmt: 'rub', align: 'right' };
    pivotStyles[`D${r}`] = { bold: true, bg: '#ECFDF5', color: '#107C41', numFmt: 'rub', align: 'right' };
    pivotStyles[`E${r}`] = { bold: true, bg: '#ECFDF5', color: '#107C41', numFmt: 'rub', align: 'right' };

    const newId = `pivot-${Date.now()}`;
    setSheets((prev) => [...prev, { id: newId, name: `Сводная_${activeSheet.name.slice(0, 14)}`, grid: pivotGrid }]);
    setStylesBySheet((prev) => ({ ...prev, [newId]: pivotStyles }));
    setActiveSheetId(newId);
    onNotify(`Сводная таблица по ${groups.size} категориям создана на новом листе.`);
  };

  const handleSendCurrentTableToWord = () => {
    if (!onSendTableToWord) return;
    let maxRow = 1;
    let maxCol = 1;
    for (let r = 1; r <= rows; r += 1) {
      for (let c = 0; c < cols; c += 1) {
        if ((grid[`${colIndexToLetter(c)}${r}`] ?? '').trim() !== '') {
          maxRow = Math.max(maxRow, r);
          maxCol = Math.max(maxCol, c + 1);
        }
      }
    }
    const rowsHtml: string[] = [];
    for (let r = 1; r <= Math.min(maxRow, 15); r += 1) {
      const cellsHtml: string[] = [];
      for (let c = 0; c < Math.min(maxCol, 8); c += 1) {
        const ref = `${colIndexToLetter(c)}${r}`;
        const val = formatNumberValue(evaluateCellValue(ref, grid), sheetStyles[ref]?.numFmt);
        const tag = r === 1 ? 'th' : 'td';
        cellsHtml.push(`<${tag}>${val || '—'}</${tag}>`);
      }
      rowsHtml.push(`<tr>${cellsHtml.join('')}</tr>`);
    }
    onSendTableToWord(`<h2>Таблица из OmniExcel: ${activeSheet.name}</h2><table><tbody>${rowsHtml.join('')}</tbody></table>`);
  };

  const handleSendCurrentKpiToSlides = () => {
    if (!onSendKpiToSlides) return;
    const metricsLines: string[] = [];
    for (let r = 2; r <= Math.min(rows, 8); r += 1) {
      const name = evaluateCellValue(`A${r}`, grid).trim();
      const val = evaluateCellValue(`C${r}`, grid).trim();
      if (name && val && !/^Среднее/i.test(name)) {
        const num = Number(val);
        const formatted = Number.isFinite(num) ? `${num.toLocaleString('ru-RU')} ₽` : val;
        metricsLines.push(`${formatted} | ${name}`);
      }
    }
    onSendKpiToSlides({
      id: `excel-kpi-${Date.now()}`,
      title: `Сводка из Excel: ${activeSheet.name}`,
      subtitle: `Автоматический импорт ключевых показателей (${new Date().toLocaleDateString('ru-RU')})`,
      body: metricsLines.slice(0, 4).join('\n') || '0 ₽ | Нет данных',
      notes: `Слайд сформирован напрямую из книги ${title} (лист «${activeSheet.name}»).`,
      layout: 'metrics',
      transition: 'fade',
    });
  };

  // Column maximums for In-Cell Data Bars & Heat Map visualization
  const colMaxNumeric = useMemo(() => {
    if (!showDataBars && !heatMapMode) return {} as Record<number, number>;
    const maxMap: Record<number, number> = {};
    for (let c = 0; c < cols; c += 1) {
      let maxVal = 0;
      for (let r = 2; r <= rows; r += 1) {
        const ref = `${colIndexToLetter(c)}${r}`;
        const label = evaluateCellValue(`A${r}`, grid);
        if (/^ИТОГО/i.test(label)) continue;
        const n = Math.abs(Number(evaluateCellValue(ref, grid)));
        if (Number.isFinite(n) && n > maxVal) maxVal = n;
      }
      if (maxVal > 0) maxMap[c] = maxVal;
    }
    return maxMap;
  }, [showDataBars, grid, rows, cols]);

  const mutateGrid = (updater: (prev: CellGrid) => CellGrid) => {
    if (isActiveSheetProtected) {
      onNotify('Лист защищён от редактирования. Снимите защиту на вкладке «Вид».');
      return;
    }
    setSheets((prevSheets) => {
      setUndoStack((u) => [...u.slice(-24), prevSheets]);
      setRedoStack([]);
      return prevSheets.map((sh) =>
        sh.id === activeSheet.id ? { ...sh, grid: updater(sh.grid) } : sh
      );
    });
  };

  const handleCellChange = (cellId: string, val: string) => {
    mutateGrid((prev) => ({ ...prev, [cellId]: val }));
  };

  const handleCopyAboveDown = () => {
    if (isActiveSheetProtected) {
      onNotify('Лист защищён от редактирования. Снимите защиту на вкладке «Вид».');
      return;
    }
    const parsedTarget = parseCellRef(selectedCell);
    if (!parsedTarget) return;
    if (rangeAnchor && rangeAnchor !== selectedCell) {
      const a = parseCellRef(rangeAnchor);
      const b = parsedTarget;
      if (a) {
        const minRow = Math.min(a.row, b.row);
        const maxRow = Math.max(a.row, b.row);
        const minCol = Math.min(a.col, b.col);
        const maxCol = Math.max(a.col, b.col);
        if (maxRow > minRow) {
          mutateGrid((prev) => {
            const next = { ...prev };
            for (let c = minCol; c <= maxCol; c += 1) {
              const colL = colIndexToLetter(c);
              const srcVal = prev[`${colL}${minRow}`] ?? '';
              for (let r = minRow + 1; r <= maxRow; r += 1) {
                next[`${colL}${r}`] = shiftFormulaRowRefs(srcVal, r - minRow);
              }
            }
            return next;
          });
          onNotify(`Диапазон заполнен вниз (Ctrl+D): строки ${minRow}–${maxRow}.`);
          return;
        }
      }
    }
    if (parsedTarget.row <= 1) {
      onNotify('Выберите ячейку ниже первой строки для копирования сверху (Ctrl+D).');
      return;
    }
    const colL = colIndexToLetter(parsedTarget.col);
    const srcRef = `${colL}${parsedTarget.row - 1}`;
    const srcVal = grid[srcRef] ?? '';
    const shifted = shiftFormulaRowRefs(srcVal, 1);
    mutateGrid((prev) => ({ ...prev, [selectedCell]: shifted }));
    onNotify(`Скопировано из ${srcRef} в ${selectedCell} (Ctrl+D).`);
  };

  const handleTextToColumns = () => {
    const parsed = parseCellRef(selectedCell);
    const startCol = parsed ? parsed.col : 0;
    const rawDelim = splitDelimiter === '\\t' ? '\t' : splitDelimiter;
    if (!rawDelim) {
      onNotify('Укажите разделитель для разбиения текста по столбцам.');
      return;
    }
    let affectedRows = 0;
    let maxParts = 1;
    const splitPlan: Array<{ row: number; parts: string[] }> = [];
    for (let r = 2; r <= rows; r += 1) {
      const ref = `${colIndexToLetter(startCol)}${r}`;
      const val = (grid[ref] ?? '').trim();
      if (!val || val.startsWith('=')) continue;
      if (val.includes(rawDelim)) {
        const parts = val.split(rawDelim).map((p) => p.trim());
        if (parts.length > 1) {
          splitPlan.push({ row: r, parts });
          maxParts = Math.max(maxParts, parts.length);
          affectedRows += 1;
        }
      }
    }
    if (affectedRows === 0) {
      onNotify(`В столбце ${colIndexToLetter(startCol)} не найдено значений с разделителем «${splitDelimiter}».`);
      return;
    }
    const neededCols = Math.min(20, startCol + maxParts);
    if (neededCols > cols) setCols(neededCols);
    mutateGrid((prev) => {
      const next = { ...prev };
      for (const item of splitPlan) {
        item.parts.forEach((part, offset) => {
          if (startCol + offset < 20) {
            next[`${colIndexToLetter(startCol + offset)}${item.row}`] = part;
          }
        });
      }
      return next;
    });
    setShowTextToColsBar(false);
    onNotify(`Текст по столбцам: разбито строк — ${affectedRows} (до ${maxParts} столбцов).`);
  };

  const selectedRangeCells = useMemo(() => {
    if (!rangeAnchor || rangeAnchor === selectedCell) return [selectedCell];
    const expanded = expandRange(rangeAnchor, selectedCell);
    return expanded.length > 0 ? expanded : [selectedCell];
  }, [rangeAnchor, selectedCell]);

  const selectedRangeSet = useMemo(() => new Set(selectedRangeCells), [selectedRangeCells]);

  const updateSelectedCellsStyle = (patch: Partial<CellStyle>) => {
    setStylesBySheet((prev) => {
      const current = { ...(prev[activeSheet.id] || {}) };
      for (const ref of selectedRangeCells) {
        current[ref] = { ...(current[ref] || {}), ...patch };
      }
      return { ...prev, [activeSheet.id]: current };
    });
  };

  // Formula autocomplete candidates when typing `=...` (450+ HyperFormula + Excel 365 EN/RU!)
  const rawFormula = grid[selectedCell] ?? '';
  const autocompleteSuggestions = useMemo(() => {
    if (!rawFormula.startsWith('=')) return [];
    const tokenMatch = /^=([A-ZА-ЯЁ.0-9]*)$/i.exec(rawFormula.trim());
    if (!tokenMatch) return [];
    const prefix = tokenMatch[1].toUpperCase();
    if (!prefix) return MERGED_EXCEL_FUNCTION_CATALOG.slice(0, 8);
    // Check Russian alias prefixes first
    const ruMatchedCanonicals = new Set<string>();
    for (const [ruName, enName] of Object.entries(RU_EXCEL_FUNCTION_ALIASES)) {
      if (ruName.startsWith(prefix)) ruMatchedCanonicals.add(enName);
    }
    return MERGED_EXCEL_FUNCTION_CATALOG.filter(
      (fn) => fn.name.startsWith(prefix) || ruMatchedCanonicals.has(fn.name)
    ).slice(0, 8);
  }, [rawFormula]);

  // Merged cells lookup map for current sheet
  const mergedCellMeta = useMemo(() => {
    const list = mergedRangesBySheet[activeSheet.id] || [];
    const spans = new Map<string, { colSpan: number; rowSpan: number }>();
    const hidden = new Set<string>();
    for (const item of list) {
      const a = parseCellRef(item.start);
      const b = parseCellRef(item.end);
      if (!a || !b) continue;
      const minR = Math.min(a.row, b.row);
      const maxR = Math.max(a.row, b.row);
      const minC = Math.min(a.col, b.col);
      const maxC = Math.max(a.col, b.col);
      const topLeft = `${colIndexToLetter(minC)}${minR}`;
      spans.set(topLeft, { colSpan: maxC - minC + 1, rowSpan: maxR - minR + 1 });
      for (let r = minR; r <= maxR; r += 1) {
        for (let c = minC; c <= maxC; c += 1) {
          const ref = `${colIndexToLetter(c)}${r}`;
          if (ref !== topLeft) hidden.add(ref);
        }
      }
    }
    return { spans, hidden };
  }, [mergedRangesBySheet, activeSheet.id]);

  // Duplicate value detector across active sheet (for Duplicate Highlighting)
  const duplicateValueSet = useMemo(() => {
    if (!highlightDuplicates) return new Set<string>();
    const counts = new Map<string, number>();
    for (let r = 2; r <= rows; r += 1) {
      for (let c = 0; c < cols; c += 1) {
        const val = evaluateCellValue(`${colIndexToLetter(c)}${r}`, grid, new Set(), namedRanges)
          .trim()
          .toLowerCase();
        if (!val) continue;
        counts.set(val, (counts.get(val) || 0) + 1);
      }
    }
    const dups = new Set<string>();
    for (const [k, cnt] of counts.entries()) {
      if (cnt > 1) dups.add(k);
    }
    return dups;
  }, [highlightDuplicates, grid, rows, cols, namedRanges]);

  const handleToggleMergeSelectedRange = () => {
    const existing = mergedRangesBySheet[activeSheet.id] || [];
    // If selectedCell is already merged, unmerge it
    const existingIdx = existing.findIndex((m) => m.start === selectedCell || m.end === selectedCell);
    if (existingIdx >= 0) {
      setMergedRangesBySheet((prev) => ({
        ...prev,
        [activeSheet.id]: (prev[activeSheet.id] || []).filter((_, i) => i !== existingIdx),
      }));
      onNotify(`Объединение ячеек в ${selectedCell} снято.`);
      return;
    }
    // Merge anchor..selectedCell OR selectedCell + right neighbor if single cell selected
    let startRef = rangeAnchor || selectedCell;
    let endRef = selectedCell;
    if (startRef === endRef) {
      const p = parseCellRef(selectedCell);
      if (!p || p.col + 1 >= cols) {
        onNotify('Выделите диапазон через Shift+клик или выберите ячейку левее правого края.');
        return;
      }
      endRef = `${colIndexToLetter(p.col + 1)}${p.row}`;
    }
    const a = parseCellRef(startRef);
    const b = parseCellRef(endRef);
    if (!a || !b) return;
    const normStart = `${colIndexToLetter(Math.min(a.col, b.col))}${Math.min(a.row, b.row)}`;
    const normEnd = `${colIndexToLetter(Math.max(a.col, b.col))}${Math.max(a.row, b.row)}`;
    setMergedRangesBySheet((prev) => ({
      ...prev,
      [activeSheet.id]: [...(prev[activeSheet.id] || []), { start: normStart, end: normEnd }],
    }));
    updateSelectedCellsStyle({ align: 'center' });
    setSelectedCell(normStart);
    setRangeAnchor(null);
    onNotify(`Ячейки ${normStart}:${normEnd} объединены и выровнены по центру.`);
  };

  const handleApplyScenarioMultiplier = (label: string, factor: number) => {
    // Auto-save baseline if not yet saved
    setScenarios((prev) =>
      prev.some((s) => s.name === 'Базовый')
        ? prev
        : [{ id: 'sc-base', name: 'Базовый', grid: { ...grid } }, ...prev]
    );
    mutateGrid((prev) => {
      const next = { ...prev };
      for (const [ref, raw] of Object.entries(prev)) {
        if (!raw || raw.startsWith('=')) continue;
        const p = parseCellRef(ref);
        if (!p || p.row === 1) continue;
        const n = Number(raw);
        if (Number.isFinite(n) && raw.trim() !== '') {
          next[ref] = String(Math.round(n * factor));
        }
      }
      return next;
    });
    onNotify(`Применён What-If сценарий «${label}» (коэффициент ×${factor}).`);
  };

  const handleInsertSubtotals = () => {
    const groups = new Map<string, number[]>();
    for (let r = 2; r <= rows; r += 1) {
      const aVal = evaluateCellValue(`A${r}`, grid, new Set(), namedRanges).trim();
      if (!aVal || /^ИТОГО|Среднее|Подытог/i.test(aVal)) continue;
      const cat = evaluateCellValue(`B${r}`, grid, new Set(), namedRanges).trim() || 'Прочее';
      const arr = groups.get(cat) || [];
      arr.push(r);
      groups.set(cat, arr);
    }
    if (groups.size === 0) {
      onNotify('Не найдено строк для расчёта промежуточных итогов.');
      return;
    }
    const newGrid: CellGrid = {};
    for (let c = 0; c < cols; c += 1) {
      const h = `${colIndexToLetter(c)}1`;
      if (grid[h]) newGrid[h] = grid[h];
    }
    let outRow = 2;
    const subtotalRows: number[] = [];
    for (const [cat, rowList] of groups.entries()) {
      const startR = outRow;
      for (const srcR of rowList) {
        for (let c = 0; c < cols; c += 1) {
          const val = grid[`${colIndexToLetter(c)}${srcR}`];
          if (val !== undefined) newGrid[`${colIndexToLetter(c)}${outRow}`] = val;
        }
        outRow += 1;
      }
      const endR = outRow - 1;
      newGrid[`A${outRow}`] = `Подытог: ${cat}`;
      newGrid[`B${outRow}`] = String(rowList.length);
      newGrid[`C${outRow}`] = `=SUM(C${startR}:C${endR})`;
      newGrid[`D${outRow}`] = `=SUM(D${startR}:D${endR})`;
      newGrid[`E${outRow}`] = `=C${outRow}-D${outRow}`;
      subtotalRows.push(outRow);
      outRow += 1;
    }
    const newId = `subtotal-${Date.now()}`;
    const subStyles: Record<string, CellStyle> = {};
    for (const sr of subtotalRows) {
      for (let c = 0; c < 5; c += 1) {
        subStyles[`${colIndexToLetter(c)}${sr}`] = {
          bold: true,
          bg: '#ECFDF5',
          border: 'bottom-double',
          numFmt: c >= 2 ? 'rub' : undefined,
        };
      }
    }
    setSheets((prev) => [...prev, { id: newId, name: `Подытоги_${activeSheet.name.slice(0, 10)}`, grid: newGrid }]);
    setStylesBySheet((prev) => ({ ...prev, [newId]: subStyles }));
    setActiveSheetId(newId);
    onNotify(`Промежуточные итоги построены по ${groups.size} категориям.`);
  };

  const handleRunMacro = (macro: 'trim' | 'round' | 'vat20' | 'compact') => {
    if (macro === 'trim') {
      mutateGrid((prev) => {
        const next: CellGrid = {};
        for (const [k, v] of Object.entries(prev)) {
          next[k] = v.startsWith('=') ? v : v.replace(/\s+/g, ' ').trim();
        }
        return next;
      });
      onNotify('Макрос выполнен: удалены лишние пробелы (TRIM) во всех ячейках.');
    } else if (macro === 'round') {
      mutateGrid((prev) => {
        const next: CellGrid = { ...prev };
        for (const [k, v] of Object.entries(prev)) {
          if (!v || v.startsWith('=')) continue;
          const n = Number(v);
          if (Number.isFinite(n)) next[k] = String(Math.round(n));
        }
        return next;
      });
      onNotify('Макрос выполнен: все числа округлены до целых.');
    } else if (macro === 'vat20') {
      mutateGrid((prev) => {
        const next: CellGrid = { ...prev };
        for (const [k, v] of Object.entries(prev)) {
          if (!v || v.startsWith('=')) continue;
          const p = parseCellRef(k);
          if (!p || p.row === 1) continue;
          const n = Number(v);
          if (Number.isFinite(n)) next[k] = String(Math.round(n * 1.2));
        }
        return next;
      });
      onNotify('Макрос выполнен: к числовым значениям добавлен НДС +20%.');
    } else if (macro === 'compact') {
      mutateGrid((prev) => {
        const kept: string[][] = [];
        for (let r = 1; r <= rows; r += 1) {
          const vals = Array.from({ length: cols }, (_, c) => prev[`${colIndexToLetter(c)}${r}`] ?? '');
          if (vals.some((v) => v.trim() !== '')) kept.push(vals);
        }
        const next: CellGrid = {};
        kept.forEach((vals, rIdx) => {
          vals.forEach((val, cIdx) => {
            if (val) next[`${colIndexToLetter(cIdx)}${rIdx + 1}`] = val;
          });
        });
        return next;
      });
      onNotify('Макрос выполнен: пустые строки удалены.');
    }
  };

  const precedentSet = useMemo(() => {
    if (!highlightPrecedents || !rawFormula.startsWith('=')) return new Set<string>();
    return new Set(extractPrecedentRefs(rawFormula, namedRanges));
  }, [highlightPrecedents, rawFormula, namedRanges]);

  // Live Pivot Table computation
  const sheetHeaders = useMemo(() => {
    const out: Array<{ col: number; label: string }> = [];
    for (let c = 0; c < cols; c += 1) {
      const h = evaluateCellValue(`${colIndexToLetter(c)}1`, grid, new Set(), namedRanges).trim();
      out.push({ col: c, label: h || `Столбец ${colIndexToLetter(c)}` });
    }
    return out;
  }, [cols, grid, namedRanges]);

  const pivotSummary = useMemo(() => {
    const groups = new Map<string, number[]>();
    const gLetter = colIndexToLetter(pivotGroupCol);
    const vLetter = colIndexToLetter(pivotValueCol);
    for (let r = 2; r <= rows; r += 1) {
      const firstCell = evaluateCellValue(`A${r}`, grid, new Set(), namedRanges).trim();
      if (/^ИТОГО|Среднее/i.test(firstCell)) continue;
      const gKey = evaluateCellValue(`${gLetter}${r}`, grid, new Set(), namedRanges).trim();
      if (!gKey) continue;
      const vRaw = evaluateCellValue(`${vLetter}${r}`, grid, new Set(), namedRanges).trim();
      const num = Number(vRaw.replace(',', '.'));
      const arr = groups.get(gKey) || [];
      if (Number.isFinite(num)) arr.push(num);
      else if (pivotAgg === 'COUNT') arr.push(1);
      groups.set(gKey, arr);
    }
    const items = Array.from(groups.entries()).map(([group, vals]) => {
      let value = 0;
      if (pivotAgg === 'COUNT') value = vals.length;
      else if (vals.length > 0) {
        if (pivotAgg === 'SUM') value = vals.reduce((a, b) => a + b, 0);
        else if (pivotAgg === 'AVERAGE') value = vals.reduce((a, b) => a + b, 0) / vals.length;
        else if (pivotAgg === 'MIN') value = Math.min(...vals);
        else value = Math.max(...vals);
      }
      return { group, count: vals.length, value: Number(value.toFixed(2)) };
    });
    const grandTotal = items.reduce((acc, it) => acc + it.value, 0);
    return { items, grandTotal: Number(grandTotal.toFixed(2)) };
  }, [grid, rows, pivotGroupCol, pivotValueCol, pivotAgg, namedRanges]);

  const handleInsertPivotSheet = () => {
    const newGrid: CellGrid = {
      A1: sheetHeaders[pivotGroupCol]?.label || 'Группа',
      B1: 'Записей',
      C1: `${pivotAgg}(${sheetHeaders[pivotValueCol]?.label || 'Значение'})`,
    };
    pivotSummary.items.forEach((item, idx) => {
      const rowNum = idx + 2;
      newGrid[`A${rowNum}`] = item.group;
      newGrid[`B${rowNum}`] = String(item.count);
      newGrid[`C${rowNum}`] = String(item.value);
    });
    const totalRow = pivotSummary.items.length + 2;
    newGrid[`A${totalRow}`] = 'ИТОГО';
    newGrid[`B${totalRow}`] = `=SUM(B2:B${Math.max(2, totalRow - 1)})`;
    newGrid[`C${totalRow}`] = `=SUM(C2:C${Math.max(2, totalRow - 1)})`;

    const id = `pivot-${Date.now()}`;
    setSheets((prev) => [...prev, { id, name: `Сводная ${prev.length + 1}`, grid: newGrid }]);
    setActiveSheetId(id);
    setShowPivotModal(false);
    onNotify(`Создан лист со сводной таблицей (${pivotSummary.items.length} групп).`);
  };

  // Live selection aggregations for status bar (just like MS Excel!)
  const rangeSummary = useMemo(() => {
    const nums: number[] = [];
    for (const ref of selectedRangeCells) {
      const evaluated = evaluateCellValue(ref, grid, new Set(), namedRanges);
      if (evaluated !== '' && !evaluated.startsWith('#')) {
        const n = Number(evaluated);
        if (Number.isFinite(n)) nums.push(n);
      }
    }
    if (nums.length === 0) return null;
    const sum = nums.reduce((a, b) => a + b, 0);
    return {
      count: nums.length,
      sum,
      avg: sum / nums.length,
      min: Math.min(...nums),
      max: Math.max(...nums),
    };
  }, [selectedRangeCells, grid, namedRanges]);

  // Chart data from columns A (label) & C (value)
  const chartData = useMemo(() => {
    const out: Array<{ label: string; value: number }> = [];
    for (let r = 2; r <= Math.min(rows, 12); r += 1) {
      const label = evaluateCellValue(`A${r}`, grid).trim();
      const val = Number(evaluateCellValue(`C${r}`, grid));
      if (label && !/^ИТОГО|Среднее/i.test(label) && Number.isFinite(val) && val > 0) {
        out.push({ label, value: val });
      }
    }
    return out;
  }, [grid, rows]);

  const proChartPoints = useMemo<ExcelChartPoint[]>(() => {
    const out: ExcelChartPoint[] = [];
    for (let r = 2; r <= Math.min(rows, 14); r += 1) {
      const label = evaluateCellValue(`A${r}`, grid).trim();
      if (!label || /^ИТОГО|Среднее/i.test(label)) continue;
      const planRaw = Number(evaluateCellValue(`C${r}`, grid));
      const factRaw = Number(evaluateCellValue(`D${r}`, grid));
      const plan = Number.isFinite(planRaw) ? planRaw : 0;
      const fact = Number.isFinite(factRaw) ? factRaw : plan;
      if (plan !== 0 || fact !== 0) {
        out.push({ label, plan, fact });
      }
    }
    return out.length > 0
      ? out
      : chartData.map((d) => ({ label: d.label, plan: d.value, fact: d.value }));
  }, [grid, rows, chartData]);

  const handleSortSelectedColumn = (direction: 'asc' | 'desc') => {
    const parsed = parseCellRef(selectedCell);
    if (!parsed) return;
    const sortColLetter = colIndexToLetter(parsed.col);
    mutateGrid((prev) => {
      const next: CellGrid = { ...prev };
      const dataRows: Array<{ key: string; num: number; values: string[] }> = [];
      let lastDataRow = 1;
      for (let r = 2; r <= rows; r += 1) {
        const rowVals: string[] = [];
        let hasAny = false;
        for (let c = 0; c < cols; c += 1) {
          const v = prev[`${colIndexToLetter(c)}${r}`] ?? '';
          if (v.trim() !== '') hasAny = true;
          rowVals.push(v);
        }
        if (!hasAny) continue;
        // Keep ИТОГО / Среднее summary rows untouched
        if (/^ИТОГО|Среднее/i.test(rowVals[0] || '')) break;
        lastDataRow = r;
        const evalKey = evaluateCellValue(`${sortColLetter}${r}`, prev);
        dataRows.push({
          key: evalKey.toLowerCase(),
          num: Number(evalKey),
          values: rowVals,
        });
      }
      dataRows.sort((a, b) => {
        const bothNum = Number.isFinite(a.num) && Number.isFinite(b.num);
        const cmp = bothNum ? a.num - b.num : a.key.localeCompare(b.key, 'ru');
        return direction === 'asc' ? cmp : -cmp;
      });
      dataRows.forEach((rowObj, idx) => {
        const targetRow = idx + 2;
        if (targetRow <= lastDataRow) {
          rowObj.values.forEach((v, c) => {
            next[`${colIndexToLetter(c)}${targetRow}`] = v;
          });
        }
      });
      return next;
    });
    onNotify(`Столбец ${sortColLetter} отсортирован (${direction === 'asc' ? 'А→Я' : 'Я→А'}).`);
  };

  const handleFillDown = () => {
    const parsed = parseCellRef(selectedCell);
    if (!parsed) return;
    const sourceVal = grid[selectedCell] ?? '';
    const colLetter = colIndexToLetter(parsed.col);
    mutateGrid((prev) => {
      const next = { ...prev };
      for (let step = 1; step <= 4 && parsed.row + step <= rows; step += 1) {
        const targetRef = `${colLetter}${parsed.row + step}`;
        next[targetRef] = shiftFormulaRowRefs(sourceVal, step);
      }
      return next;
    });
    onNotify(`Значение/формула из ${selectedCell} протянуты на 4 строки вниз.`);
  };

  const handleCellKeyDown = (e: React.KeyboardEvent<HTMLInputElement>, r: number, c: number) => {
    if (e.key === 'Enter') {
      e.preventDefault();
      const nextR = e.shiftKey ? Math.max(1, r - 1) : Math.min(rows, r + 1);
      setRangeAnchor(null);
      setSelectedCell(`${colIndexToLetter(c)}${nextR}`);
    } else if (e.key === 'Tab') {
      e.preventDefault();
      const nextC = e.shiftKey ? Math.max(0, c - 1) : Math.min(cols - 1, c + 1);
      setRangeAnchor(null);
      setSelectedCell(`${colIndexToLetter(nextC)}${r}`);
    } else if (e.key === 'ArrowDown' && e.altKey) {
      e.preventDefault();
      setSelectedCell(`${colIndexToLetter(c)}${Math.min(rows, r + 1)}`);
    } else if (e.key === 'ArrowUp' && e.altKey) {
      e.preventDefault();
      setSelectedCell(`${colIndexToLetter(c)}${Math.max(1, r - 1)}`);
    }
  };

  const handlePasteTsv = (e: React.ClipboardEvent<HTMLInputElement>, startRow: number, startCol: number) => {
    const text = e.clipboardData.getData('text/plain');
    if (!text.includes('\t') && !text.includes('\n')) return;
    e.preventDefault();
    const lines = text.replace(/\r\n/g, '\n').split('\n').filter((l) => l.length > 0);
    mutateGrid((prev) => {
      const next = { ...prev };
      lines.forEach((line, rOff) => {
        const vals = line.split('\t');
        vals.forEach((val, cOff) => {
          const r = startRow + rOff;
          const c = startCol + cOff;
          if (r <= 60 && c < 20) {
            next[`${colIndexToLetter(c)}${r}`] = val.trim();
          }
        });
      });
      return next;
    });
    onNotify(`Вставлен табличный диапазон (${lines.length} строк).`);
  };

  const handleExportXlsx = async () => {
    const cleanName = title.endsWith('.xlsx') ? title : `${title}.xlsx`;
    const blob = await buildSpreadsheetBlob(sheets, 'xlsx');
    if (isNativeTauriRuntime()) {
      try {
        const savedPath = await saveNativeDocument(cleanName, new Uint8Array(await blob.arrayBuffer()));
        onNotify(`Книга сохранена на диск через Rust: ${savedPath}`);
        return;
      } catch {
        // Fallback
      }
    }
    triggerDownload(blob, cleanName);
    onNotify(`Экспортирована книга Excel «${cleanName}» через SheetJS (${sheets.length} лист.).`);
  };

  const handleExportOds = async () => {
    const cleanName = title.replace(/\.(xlsx|xls|ods)$/i, '') + '.ods';
    const blob = await buildSpreadsheetBlob(sheets, 'ods');
    triggerDownload(blob, cleanName);
    onNotify(`Экспортирована таблица LibreOffice «${cleanName}» через SheetJS.`);
  };

  const handleExportCsv = () => {
    const csv = gridToCsv(grid, rows, cols);
    const cleanName = title.replace(/\.xlsx$/i, '') + '.csv';
    triggerDownload(new Blob([csv], { type: 'text/csv;charset=utf-8' }), cleanName);
    onNotify(`Экспортирован CSV «${cleanName}».`);
  };

  const handleImportWorkbook = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    try {
      const lower = file.name.toLowerCase();
      if (lower.endsWith('.xlsx') || lower.endsWith('.xls') || lower.endsWith('.ods')) {
        const parsed = await parseXlsxBuffer(await file.arrayBuffer());
        setSheets(parsed);
        setActiveSheetId(parsed[0].id);
        setTitle(file.name);
        onNotify(`Открыта книга «${file.name}» через SheetJS (${parsed.length} лист.).`);
      } else if (
        lower.endsWith('.json') ||
        lower.endsWith('.yaml') ||
        lower.endsWith('.yml') ||
        lower.endsWith('.xml')
      ) {
        const ext = lower.endsWith('.json')
          ? 'json'
          : lower.endsWith('.xml')
            ? 'xml'
            : lower.endsWith('.yml')
              ? 'yml'
              : 'yaml';
        const structured = parseStructuredDataToGrid(await file.text(), ext);
        const sheetId = `data-${Date.now()}`;
        const label = structured.sourceFormat.toUpperCase();
        setSheets([{ id: sheetId, name: label, grid: structured.grid }]);
        setActiveSheetId(sheetId);
        setTitle(file.name.replace(/\.(json|ya?ml|xml)$/i, '.xlsx'));
        onNotify(
          `Импортирован ${label} «${file.name}» (${structured.rowCount} записей, ${structured.headers.length} столбцов).`
        );
      } else {
        const parsedCsv = parseCsvAuto(await file.text());
        const csvGrid: CellGrid = {};
        parsedCsv.gridRows.forEach((rowCells, rIdx) => {
          rowCells.forEach((val, cIdx) => {
            if (val !== '') {
              csvGrid[`${colIndexToLetter(cIdx)}${rIdx + 1}`] = val;
            }
          });
        });
        const sheetId = `csv-${Date.now()}`;
        setSheets([{ id: sheetId, name: 'CSV', grid: csvGrid }]);
        setActiveSheetId(sheetId);
        setTitle(file.name.replace(/\.(csv|tsv)$/i, '.xlsx'));
        const delimLabel = parsedCsv.delimiter === '\t' ? 'TAB' : `«${parsedCsv.delimiter}»`;
        onNotify(
          `Импортирован CSV/TSV «${file.name}» через PapaParse (${parsedCsv.gridRows.length} стр., разделитель ${delimLabel}).`
        );
      }
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Не удалось открыть таблицу.');
    }
  };

  const handleFillSeriesDown = () => {
    const parsed = parseCellRef(selectedCell);
    if (!parsed) return;
    const colL = colIndexToLetter(parsed.col);
    const baseRaw = evaluateCellValue(selectedCell, grid, new Set(), namedRanges);
    const startNum = Number(baseRaw.replace(',', '.'));
    const baseNum = Number.isFinite(startNum) && baseRaw.trim() !== '' ? startNum : 1;
    mutateGrid((prev) => {
      const next = { ...prev };
      for (let step = 0; step < 5; step += 1) {
        const r = parsed.row + step;
        if (r <= rows) next[`${colL}${r}`] = String(baseNum + step);
      }
      return next;
    });
    onNotify(`Заполнена серия чисел от ${baseNum} до ${baseNum + 4} в столбце ${colL}.`);
  };

  const handleTransposeActiveTable = () => {
    let maxR = 1;
    let maxC = 0;
    for (let r = 1; r <= rows; r += 1) {
      for (let c = 0; c < cols; c += 1) {
        const ref = `${colIndexToLetter(c)}${r}`;
        if ((grid[ref] ?? '').trim() !== '') {
          if (r > maxR) maxR = r;
          if (c > maxC) maxC = c;
        }
      }
    }
    const newGrid: CellGrid = {};
    for (let r = 1; r <= maxR; r += 1) {
      for (let c = 0; c <= maxC; c += 1) {
        const srcRef = `${colIndexToLetter(c)}${r}`;
        const dstRef = `${colIndexToLetter(r - 1)}${c + 1}`;
        newGrid[dstRef] = evaluateCellValue(srcRef, grid, new Set(), namedRanges);
      }
    }
    const newId = `transpose-${Date.now()}`;
    const neededCols = Math.max(cols, maxR);
    if (neededCols > cols) setCols(Math.min(20, neededCols));
    setSheets((prev) => [...prev, { id: newId, name: `Трансп. ${prev.length + 1}`, grid: newGrid }]);
    setActiveSheetId(newId);
    onNotify(`Создан транспонированный лист (${maxC + 1}×${maxR}).`);
  };

  const visibleRowIndices = useMemo(() => {
    const q = filterQuery.trim().toLowerCase();
    const result: number[] = [];
    for (let r = 1; r <= rows; r += 1) {
      if (r === 1 || !q) {
        result.push(r);
        continue;
      }
      let matched = false;
      for (let c = 0; c < cols; c += 1) {
        const val = evaluateCellValue(`${colIndexToLetter(c)}${r}`, grid).toLowerCase();
        if (val.includes(q)) {
          matched = true;
          break;
        }
      }
      if (matched) result.push(r);
    }
    return result;
  }, [filterQuery, rows, cols, grid]);

  return (
    <div className="omni-dark-surface flex flex-1 flex-col bg-[#F3F4F6] dark:bg-[#0F172A]">
      <input
        ref={fileInputRef}
        type="file"
        accept=".xlsx,.xls,.ods,.csv,.tsv,.json,.yaml,.yml,.xml"
        onChange={(e) => void handleImportWorkbook(e)}
        className="hidden"
      />
      <input
        ref={receiptInputRef}
        type="file"
        accept="image/png,image/jpeg,image/webp,image/bmp,.txt,.log"
        onChange={(e) => {
          const f = e.target.files?.[0];
          e.target.value = '';
          if (!f) return;
          void (async () => {
            setIsScanningReceipt(true);
            try {
              const rawText = /\.(txt|log)$/i.test(f.name)
                ? await f.text()
                : (await recognizeImageOfflineOcr(f, 'rus+eng')).text;
              const parsed = parseReceiptOrStatementToRows(rawText);
              if (parsed.entries.length === 0) {
                onNotify('Не удалось выделить строки с суммами в чеке/выписке. Проверьте чёткость текста.');
                return;
              }
              const newId = `ocr-rcpt-${Date.now()}`;
              setSheets((prev) => [
                ...prev,
                {
                  id: newId,
                  name: `Чек_${sheets.length + 1}`,
                  grid: parsed.grid,
                },
              ]);
              setActiveSheetId(newId);
              onNotify(`Офлайн OCR выделил ${parsed.entries.length} позиций с категориями на новый лист.`);
            } catch (err) {
              onNotify(err instanceof Error ? err.message : 'Ошибка офлайн-распознавания чека.');
            } finally {
              setIsScanningReceipt(false);
            }
          })();
        }}
        className="hidden"
      />

      {/* Excel Ribbon Sub-Tabs */}
      <div
        className="no-print flex items-center gap-1 border-b border-[#E2E5EC] bg-[#F8FAFC] px-3 text-xs overflow-x-auto"
        role="tablist"
        aria-label="Вкладки ленты MS Office"
      >
        {(['Файл', 'Главная', 'Вставка', 'Формулы и Данные', 'Вид'] as const).map((tab) => {
          const active = ribbonTab === tab;
          return (
            <button
              key={tab}
              type="button"
              role="tab"
              aria-selected={active}
              onClick={() => setRibbonTab(tab)}
              className={`relative px-3 py-2 font-medium transition-colors whitespace-nowrap shrink-0 ${
                active ? 'text-[#107C41] font-semibold' : 'text-[#475569] hover:text-[#1E2430]'
              }`}
            >
              {tab}
              {active && (
                <span
                  className="absolute bottom-0 left-2 right-2 h-[2px] rounded-t bg-[#107C41]"
                  aria-hidden="true"
                />
              )}
            </button>
          );
        })}
      </div>

      {/* Contextual Excel Ribbon Commands */}
      <div className="no-print flex flex-wrap items-center gap-1.5 border-b border-[#D8DDE6] bg-white px-3 py-1.5 text-xs">
        {ribbonTab === 'Файл' && (
          <>
            <label className="inline-flex items-center gap-1.5 text-[11px] text-[#525C6E]">
              <span>Книга:</span>
              <input
                type="text"
                value={title}
                onChange={(e) => setTitle(e.target.value)}
                className="w-44 rounded border border-[#CBD5E1] px-2 py-1 text-xs font-medium text-[#1E2430]"
              />
            </label>
            <div className="h-5 w-px bg-[#E2E5EC]" />
            <button
              type="button"
              onClick={() => fileInputRef.current?.click()}
              className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#1E2430] hover:bg-[#F3F4F6]"
            >
              <Upload className="h-3.5 w-3.5 text-[#107C41]" />
              <span>Открыть .xlsx / .csv / .json / .yaml / .xml</span>
            </button>
            <button
              type="button"
              onClick={() => void handleExportXlsx()}
              className="inline-flex items-center gap-1.5 rounded bg-[#ECFDF5] px-2.5 py-1.5 font-semibold text-[#107C41] hover:bg-[#D1FAE5]"
            >
              <Download className="h-3.5 w-3.5" />
              <span>Сохранить .xlsx</span>
            </button>
            <button
              type="button"
              onClick={() => void handleExportOds()}
              className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#334155] hover:bg-[#F3F4F6]"
            >
              <Download className="h-3.5 w-3.5 text-[#107C41]" />
              <span>Экспорт .ods</span>
            </button>
            <button
              type="button"
              onClick={handleExportCsv}
              className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#334155] hover:bg-[#F3F4F6]"
            >
              <Download className="h-3.5 w-3.5" />
              <span>CSV</span>
            </button>
            <button
              type="button"
              onClick={handleExportYaml}
              className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#334155] hover:bg-[#F3F4F6]"
            >
              <FileJson className="h-3.5 w-3.5 text-[#107C41]" />
              <span>YAML</span>
            </button>
            <button
              type="button"
              onClick={handleExportXml}
              className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#334155] hover:bg-[#F3F4F6]"
            >
              <Code2 className="h-3.5 w-3.5 text-[#185ABD]" />
              <span>XML</span>
            </button>
          </>
        )}

        {ribbonTab === 'Главная' && (
          <>
            <div className="flex items-center gap-0.5 pr-1.5 border-r border-[#E2E5EC]">
              <button
                type="button"
                disabled={undoStack.length === 0}
                onClick={() => {
                  const prev = undoStack[undoStack.length - 1];
                  if (!prev) return;
                  setUndoStack((u) => u.slice(0, -1));
                  setRedoStack((r) => [...r, sheets]);
                  setSheets(prev);
                }}
                aria-label="Отменить"
                className="rounded p-1.5 text-[#334155] hover:bg-[#F3F4F6] disabled:opacity-35"
              >
                <Undo2 className="h-3.5 w-3.5" />
              </button>
              <button
                type="button"
                disabled={redoStack.length === 0}
                onClick={() => {
                  const next = redoStack[redoStack.length - 1];
                  if (!next) return;
                  setRedoStack((r) => r.slice(0, -1));
                  setUndoStack((u) => [...u, sheets]);
                  setSheets(next);
                }}
                aria-label="Повторить"
                className="rounded p-1.5 text-[#334155] hover:bg-[#F3F4F6] disabled:opacity-35"
              >
                <Redo2 className="h-3.5 w-3.5" />
              </button>
            </div>

            {/* Per-cell Typography */}
            <div className="flex items-center gap-0.5 pr-1.5 border-r border-[#E2E5EC]">
              <button
                type="button"
                onClick={() => updateSelectedCellsStyle({ bold: !activeStyle.bold })}
                aria-pressed={Boolean(activeStyle.bold)}
                title="Полужирный для ячейки"
                className={`rounded p-1.5 ${activeStyle.bold ? 'bg-[#ECFDF5] text-[#107C41]' : 'text-[#334155] hover:bg-[#F3F4F6]'}`}
              >
                <Bold className="h-3.5 w-3.5" />
              </button>
              <button
                type="button"
                onClick={() => updateSelectedCellsStyle({ italic: !activeStyle.italic })}
                aria-pressed={Boolean(activeStyle.italic)}
                title="Курсив для ячейки"
                className={`rounded p-1.5 ${activeStyle.italic ? 'bg-[#ECFDF5] text-[#107C41]' : 'text-[#334155] hover:bg-[#F3F4F6]'}`}
              >
                <Italic className="h-3.5 w-3.5" />
              </button>
              <button
                type="button"
                onClick={() => updateSelectedCellsStyle({ align: 'left' })}
                title="По левому краю"
                className={`rounded p-1.5 ${activeStyle.align === 'left' ? 'bg-[#ECFDF5] text-[#107C41]' : 'text-[#334155] hover:bg-[#F3F4F6]'}`}
              >
                <AlignLeft className="h-3.5 w-3.5" />
              </button>
              <button
                type="button"
                onClick={() => updateSelectedCellsStyle({ align: 'center' })}
                title="По центру"
                className={`rounded p-1.5 ${activeStyle.align === 'center' ? 'bg-[#ECFDF5] text-[#107C41]' : 'text-[#334155] hover:bg-[#F3F4F6]'}`}
              >
                <AlignCenter className="h-3.5 w-3.5" />
              </button>
              <button
                type="button"
                onClick={() => updateSelectedCellsStyle({ align: 'right' })}
                title="По правому краю"
                className={`rounded p-1.5 ${activeStyle.align === 'right' ? 'bg-[#ECFDF5] text-[#107C41]' : 'text-[#334155] hover:bg-[#F3F4F6]'}`}
              >
                <AlignRight className="h-3.5 w-3.5" />
              </button>
            </div>

            {/* Per-cell Fill Swatches */}
            <div className="flex items-center gap-1 pr-1.5 border-r border-[#E2E5EC]" title="Заливка ячейки">
              <span className="text-[10px] text-[#64748B]">Фон:</span>
              {FILL_SWATCHES.map((bg) => (
                <button
                  key={bg}
                  type="button"
                  onClick={() => updateSelectedCellsStyle({ bg })}
                  aria-label={`Заливка ${bg}`}
                  className="h-4 w-4 rounded border border-[#CBD5E1] transition-transform hover:scale-110"
                  style={{ backgroundColor: bg }}
                />
              ))}
            </div>

            {/* Per-cell Text Swatches */}
            <div className="hidden md:flex items-center gap-1 pr-1.5 border-r border-[#E2E5EC]" title="Цвет шрифта">
              <span className="text-[10px] text-[#64748B]">Цвет:</span>
              {TEXT_SWATCHES.map((color) => (
                <button
                  key={color}
                  type="button"
                  onClick={() => updateSelectedCellsStyle({ color })}
                  aria-label={`Цвет текста ${color}`}
                  className="h-4 w-4 rounded-full border border-[#CBD5E1]"
                  style={{ backgroundColor: color }}
                />
              ))}
            </div>

            {/* Per-cell Number Formats */}
            <div className="flex items-center gap-0.5 pr-1.5 border-r border-[#E2E5EC]">
              {(
                [
                  { id: 'general', label: '123' },
                  { id: 'rub', label: '₽' },
                  { id: 'percent', label: '%' },
                  { id: 'decimal', label: '0.00' },
                ] as const
              ).map((fmt) => (
                <button
                  key={fmt.id}
                  type="button"
                  onClick={() => updateSelectedCellsStyle({ numFmt: fmt.id, align: 'right' })}
                  className={`rounded px-2 py-1 font-mono text-[11px] ${
                    (activeStyle.numFmt || 'general') === fmt.id
                      ? 'bg-[#ECFDF5] font-semibold text-[#107C41]'
                      : 'text-[#334155] hover:bg-[#F3F4F6]'
                  }`}
                >
                  {fmt.label}
                </button>
              ))}
            </div>

            <button
              type="button"
              onClick={handleToggleMergeSelectedRange}
              title="Объединить выделенный диапазон и выровнять по центру (или снять объединение)"
              className={`inline-flex items-center gap-1 rounded px-2 py-1 font-medium whitespace-nowrap ${
                mergedCellMeta.spans.has(selectedCell)
                  ? 'bg-[#ECFDF5] text-[#107C41] font-semibold'
                  : 'text-[#334155] hover:bg-[#F3F4F6]'
              }`}
            >
              <Combine className="h-3.5 w-3.5 text-[#107C41]" />
              <span>Объединить</span>
            </button>

            <button
              type="button"
              onClick={() => updateSelectedCellsStyle({ wrap: !activeStyle.wrap })}
              aria-pressed={Boolean(activeStyle.wrap)}
              title="Перенос текста в ячейке"
              className={`inline-flex items-center gap-1 rounded px-2 py-1 font-medium whitespace-nowrap ${
                activeStyle.wrap ? 'bg-[#ECFDF5] text-[#107C41] font-semibold' : 'text-[#334155] hover:bg-[#F3F4F6]'
              }`}
            >
              <WrapText className="h-3.5 w-3.5" />
              <span>Перенос</span>
            </button>

            <label className="inline-flex items-center gap-1 text-[11px] text-[#525C6E]" title="Границы ячейки">
              <Grid2x2 className="h-3.5 w-3.5 text-[#107C41]" />
              <select
                value={activeStyle.border || 'none'}
                onChange={(e) =>
                  updateSelectedCellsStyle({ border: e.target.value as CellStyle['border'] })
                }
                aria-label="Границы ячейки"
                className="rounded border border-[#CBD5E1] bg-white px-1.5 py-1 text-[11px] text-[#1E2430]"
              >
                <option value="none">Без границ</option>
                <option value="all">Все границы</option>
                <option value="outer">Толстая рамка</option>
                <option value="bottom-double">Двойная снизу</option>
              </select>
            </label>

            <button
              type="button"
              onClick={() => {
                if (formatPainterStyle) {
                  setFormatPainterStyle(null);
                  onNotify('Формат по образцу выключен.');
                } else {
                  setFormatPainterStyle({ ...activeStyle });
                  onNotify(`Формат ячейки ${selectedCell} скопирован — кликните по целевой ячейке.`);
                }
              }}
              aria-pressed={Boolean(formatPainterStyle)}
              title="Формат по образцу: скопировать стиль ячейки и применить к следующей"
              className={`inline-flex items-center gap-1 rounded px-2 py-1 font-medium whitespace-nowrap ${
                formatPainterStyle
                  ? 'bg-[#FEF3C7] text-[#B45309] font-semibold border border-[#FCD34D]'
                  : 'text-[#334155] hover:bg-[#F3F4F6]'
              }`}
            >
              <Paintbrush className="h-3.5 w-3.5" />
              <span>Образец</span>
            </button>

            <button
              type="button"
              onClick={() => {
                const raw = grid[selectedCell] ?? '';
                const computed = evaluateCellValue(selectedCell, grid, new Set(), namedRanges);
                setCopiedCellData({ raw, computed });
                onNotify(`Ячейка ${selectedCell} скопирована для специальной вставки.`);
              }}
              title="Копировать ячейку для специальной вставки"
              className="inline-flex items-center gap-1 rounded px-2 py-1 font-medium text-[#334155] hover:bg-[#F3F4F6] whitespace-nowrap"
            >
              <ClipboardCopy className="h-3.5 w-3.5 text-[#107C41]" />
              <span>Копировать</span>
            </button>

            {copiedCellData && (
              <button
                type="button"
                onClick={() => {
                  handleCellChange(selectedCell, copiedCellData.computed);
                  onNotify(`Спец. вставка: в ${selectedCell} вставлено только значение (${copiedCellData.computed}).`);
                }}
                title="Вставить только вычисленное значение (без формулы)"
                className="inline-flex items-center gap-1 rounded bg-[#ECFDF5] px-2 py-1 font-semibold text-[#107C41] hover:bg-[#D1FAE5] whitespace-nowrap"
              >
                <ClipboardPaste className="h-3.5 w-3.5" />
                <span>Только знач.</span>
              </button>
            )}

            <button
              type="button"
              onClick={handleCopyAboveDown}
              title="Копировать значение/формулу из ячейки сверху (Ctrl+D)"
              className="inline-flex items-center gap-1 rounded px-2 py-1 font-medium text-[#334155] hover:bg-[#F3F4F6] whitespace-nowrap"
            >
              <ArrowDownToLine className="h-3.5 w-3.5 text-[#107C41]" />
              <span>Ctrl+D ↓</span>
            </button>

            <button
              type="button"
              onClick={handleFillDown}
              title="Протянуть значение/формулу вниз на 4 строки"
              className="inline-flex items-center gap-1 rounded px-2 py-1 font-medium text-[#334155] hover:bg-[#F3F4F6] whitespace-nowrap"
            >
              <span>Протянуть ×4</span>
            </button>

            <button
              type="button"
              onClick={handleFillSeriesDown}
              title="Автозаполнение числовой прогрессией (1, 2, 3...) вниз"
              className="inline-flex items-center gap-1 rounded px-2 py-1 font-medium text-[#334155] hover:bg-[#F3F4F6] whitespace-nowrap"
            >
              <span>Серия 1..N</span>
            </button>

            <button
              type="button"
              onClick={() => setRows((r) => Math.min(60, r + 5))}
              className="inline-flex items-center gap-1 rounded px-2 py-1 font-medium text-[#334155] hover:bg-[#F3F4F6] whitespace-nowrap"
            >
              <Plus className="h-3.5 w-3.5" />
              <span>Строки</span>
            </button>

            <button
              type="button"
              onClick={() => setCols((c) => Math.min(20, c + 1))}
              className="inline-flex items-center gap-1 rounded px-2 py-1 font-medium text-[#334155] hover:bg-[#F3F4F6] whitespace-nowrap"
            >
              <Plus className="h-3.5 w-3.5" />
              <span>Столбец</span>
            </button>

            <button
              type="button"
              onClick={() => void handleExportXlsx()}
              className="ml-auto inline-flex items-center gap-1.5 rounded bg-[#ECFDF5] px-2.5 py-1.5 font-semibold text-[#107C41] hover:bg-[#D1FAE5] whitespace-nowrap"
            >
              <Download className="h-3.5 w-3.5" />
              <span>Экспорт .xlsx</span>
            </button>
          </>
        )}

        {ribbonTab === 'Вставка' && (
          <>
            <button
              type="button"
              onClick={() => setShowChart((v) => !v)}
              aria-pressed={showChart}
              className={`inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-semibold ${
                showChart ? 'bg-[#ECFDF5] text-[#107C41]' : 'text-[#334155] hover:bg-[#F3F4F6]'
              }`}
            >
              <BarChart3 className="h-3.5 w-3.5" />
              <span>{showChart ? 'Скрыть диаграмму' : 'Вставить диаграмму'}</span>
            </button>
            <button
              type="button"
              onClick={() => setShowBiModal(true)}
              className="inline-flex items-center gap-1.5 rounded border border-[#107C41]/40 bg-[#ECFDF5] px-2.5 py-1.5 font-semibold text-[#107C41] hover:bg-[#D1FAE5]"
            >
              <TrendingUp className="h-3.5 w-3.5" />
              <span>BI-Дашборд (ECharts)</span>
            </button>
            <button
              type="button"
              onClick={handleGeneratePivotSheet}
              className="inline-flex items-center gap-1.5 rounded bg-[#ECFDF5] px-2.5 py-1.5 font-semibold text-[#107C41] hover:bg-[#D1FAE5]"
            >
              <TableProperties className="h-3.5 w-3.5" />
              <span>Сводная таблица</span>
            </button>
            {onSendTableToWord && (
              <button
                type="button"
                onClick={handleSendCurrentTableToWord}
                className="inline-flex items-center gap-1.5 rounded border border-[#CBD5E1] bg-white px-2.5 py-1.5 font-medium text-[#185ABD] hover:bg-[#EFF6FF]"
              >
                <FileText className="h-3.5 w-3.5" />
                <span>Вставить в Word</span>
              </button>
            )}
            {onSendKpiToSlides && (
              <button
                type="button"
                onClick={handleSendCurrentKpiToSlides}
                className="inline-flex items-center gap-1.5 rounded border border-[#CBD5E1] bg-white px-2.5 py-1.5 font-medium text-[#C43E1C] hover:bg-[#FFF7ED]"
              >
                <Presentation className="h-3.5 w-3.5" />
                <span>KPI-слайд в PowerPoint</span>
              </button>
            )}
            <div className="h-5 w-px bg-[#E2E5EC]" />
            <span className="text-[11px] text-[#525C6E]">Быстрые формулы:</span>
            {[
              { label: '=SUM', val: '=SUM(C2:C6)' },
              { label: '=XLOOKUP', val: '=XLOOKUP(A2, A2:A6, D2:D6, "Нет")' },
              { label: '=SUMIFS', val: '=SUMIFS(C2:C6, F2:F6, "В бюджете")' },
              { label: '=PMT', val: '=ROUND(PMT(0.12/12, 12, -100000), 2)' },
              { label: '=RANK', val: '=RANK(C2, C2:C6)' },
              { label: '=IFERROR', val: '=IFERROR(C2/D2, 0)' },
            ].map((fn) => (
              <button
                key={fn.label}
                type="button"
                onClick={() => handleCellChange(selectedCell, fn.val)}
                className="rounded border border-[#CBD5E1] bg-[#F8FAFC] px-2 py-1 font-mono text-[11px] text-[#107C41] hover:bg-[#ECFDF5]"
              >
                {fn.label}
              </button>
            ))}
          </>
        )}

        {ribbonTab === 'Формулы и Данные' && (
          <>
            <button
              type="button"
              onClick={() => handleSortSelectedColumn('asc')}
              className="inline-flex items-center gap-1 rounded px-2.5 py-1.5 font-medium text-[#334155] hover:bg-[#F3F4F6]"
            >
              <ArrowDownAZ className="h-3.5 w-3.5 text-[#107C41]" />
              <span>А→Я</span>
            </button>
            <button
              type="button"
              onClick={() => handleSortSelectedColumn('desc')}
              className="inline-flex items-center gap-1 rounded px-2.5 py-1.5 font-medium text-[#334155] hover:bg-[#F3F4F6]"
            >
              <ArrowUpZA className="h-3.5 w-3.5 text-[#107C41]" />
              <span>Я→А</span>
            </button>
            <button
              type="button"
              onClick={handleRemoveDuplicateRows}
              className="inline-flex items-center gap-1 rounded px-2.5 py-1.5 font-medium text-[#334155] hover:bg-[#F3F4F6]"
            >
              <CopyCheck className="h-3.5 w-3.5 text-[#107C41]" />
              <span>Удалить дубликаты</span>
            </button>
            <button
              type="button"
              onClick={() => setShowFindBar((v) => !v)}
              className={`inline-flex items-center gap-1 rounded px-2.5 py-1.5 font-medium ${
                showFindBar ? 'bg-[#ECFDF5] text-[#107C41] font-semibold' : 'text-[#334155] hover:bg-[#F3F4F6]'
              }`}
            >
              <Search className="h-3.5 w-3.5" />
              <span>Найти и заменить</span>
            </button>
            <div className="h-5 w-px bg-[#E2E5EC]" />
            <div className="inline-flex items-center gap-1.5 rounded border border-[#CBD5E1] bg-white px-2 py-1">
              <Filter className="h-3.5 w-3.5 text-[#64748B]" />
              <input
                type="text"
                value={filterQuery}
                onChange={(e) => setFilterQuery(e.target.value)}
                placeholder="Фильтр строк..."
                aria-label="Фильтр строк таблицы"
                className="w-32 bg-transparent text-xs focus:outline-none"
              />
            </div>
            <button
              type="button"
              onClick={() => {
                const parsed = parseCellRef(selectedCell);
                if (!parsed) return;
                const colL = colIndexToLetter(parsed.col);
                handleCellChange(selectedCell, `=SUM(${colL}2:${colL}${Math.max(2, parsed.row - 1)})`);
              }}
              className="inline-flex items-center gap-1 rounded bg-[#ECFDF5] px-2.5 py-1.5 font-semibold text-[#107C41] hover:bg-[#D1FAE5]"
            >
              <Sigma className="h-3.5 w-3.5" />
              <span>Автосумма</span>
            </button>
            <button
              type="button"
              onClick={() => setShowFormulaLibrary(true)}
              className="inline-flex items-center gap-1 rounded bg-[#107C41] px-2.5 py-1.5 font-semibold text-white hover:bg-[#0D6534]"
            >
              <BookOpen className="h-3.5 w-3.5" />
              <span>Каталог ({MERGED_EXCEL_FUNCTION_CATALOG.length})</span>
            </button>
            <button
              type="button"
              onClick={() => setShowNamedRanges((v) => !v)}
              aria-pressed={showNamedRanges}
              className={`inline-flex items-center gap-1 rounded px-2.5 py-1.5 font-medium ${
                showNamedRanges ? 'bg-[#ECFDF5] text-[#107C41] font-semibold' : 'text-[#334155] hover:bg-[#F3F4F6]'
              }`}
            >
              <Tag className="h-3.5 w-3.5" />
              <span>Имена ({Object.keys(namedRanges).length})</span>
            </button>
            <button
              type="button"
              onClick={() => setConditionalFmt((v) => !v)}
              aria-pressed={conditionalFmt}
              className={`inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium ${
                conditionalFmt ? 'bg-[#ECFDF5] text-[#107C41] font-semibold' : 'text-[#334155] hover:bg-[#F3F4F6]'
              }`}
            >
              <Sparkles className="h-3.5 w-3.5" />
              <span>Условн. цвет</span>
            </button>
            <button
              type="button"
              onClick={() => setHeatMapMode((v) => !v)}
              aria-pressed={heatMapMode}
              className={`inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium ${
                heatMapMode ? 'bg-[#FEF3C7] text-[#B45309] font-semibold' : 'text-[#334155] hover:bg-[#F3F4F6]'
              }`}
            >
              <Flame className="h-3.5 w-3.5" />
              <span>Тепловая карта</span>
            </button>
            <button
              type="button"
              onClick={() => setShowDataBars((v) => !v)}
              aria-pressed={showDataBars}
              className={`inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium ${
                showDataBars ? 'bg-[#ECFDF5] text-[#107C41] font-semibold' : 'text-[#334155] hover:bg-[#F3F4F6]'
              }`}
            >
              <BarChart3 className="h-3.5 w-3.5" />
              <span>Гистограммы ячеек</span>
            </button>
            <button
              type="button"
              onClick={() => setShowPivotModal(true)}
              className="inline-flex items-center gap-1 rounded border border-[#107C41]/40 bg-[#ECFDF5] px-2.5 py-1.5 font-semibold text-[#107C41] hover:bg-[#D1FAE5]"
            >
              <Table2 className="h-3.5 w-3.5" />
              <span>Сводная таблица</span>
            </button>
            <button
              type="button"
              onClick={() => {
                setGoalTargetCell(selectedCell);
                setGoalResult(null);
                setShowGoalSeekModal(true);
              }}
              className="inline-flex items-center gap-1 rounded border border-[#CBD5E1] bg-white px-2.5 py-1.5 font-medium text-[#334155] hover:bg-[#F3F4F6]"
            >
              <Crosshair className="h-3.5 w-3.5 text-[#107C41]" />
              <span>Подбор параметра</span>
            </button>
            <button
              type="button"
              onClick={() => setShowStatsModal(true)}
              className="inline-flex items-center gap-1 rounded border border-[#107C41]/40 bg-[#ECFDF5] px-2.5 py-1.5 font-semibold text-[#107C41] hover:bg-[#D1FAE5]"
            >
              <TrendingUp className="h-3.5 w-3.5" />
              <span>Пакет анализа (Статистика)</span>
            </button>
            <button
              type="button"
              onClick={() => setShowCasModal(true)}
              className="inline-flex items-center gap-1 rounded border border-[#185ABD]/40 bg-[#EFF6FF] px-2.5 py-1.5 font-semibold text-[#185ABD] hover:bg-[#DBEAFE]"
            >
              <Calculator className="h-3.5 w-3.5" />
              <span>CAS и Матрицы (Math.js)</span>
            </button>
            <button
              type="button"
              onClick={() => setShowSqlModal(true)}
              className="inline-flex items-center gap-1 rounded border border-[#107C41]/40 bg-[#F0FDF4] px-2.5 py-1.5 font-semibold text-[#107C41] hover:bg-[#DCFCE7]"
              title="SQL-запросы Power Query прямо по активному листу (AlaSQL)"
            >
              <Database className="h-3.5 w-3.5" />
              <span>SQL Query (AlaSQL)</span>
            </button>
            <button
              type="button"
              onClick={() => setShowPivotBuilderModal(true)}
              className="inline-flex items-center gap-1 rounded border border-[#107C41]/40 bg-[#F0FDF4] px-2.5 py-1.5 font-semibold text-[#107C41] hover:bg-[#DCFCE7]"
              title="Интерактивная сводная таблица (Pivot) со срезами"
            >
              <Layers className="h-3.5 w-3.5" />
              <span>Pivot + Срезы</span>
            </button>
            <button
              type="button"
              onClick={() => setShowVirtual100kModal(true)}
              className="inline-flex items-center gap-1 rounded border border-[#464775]/40 bg-[#F5F3FF] px-2.5 py-1.5 font-semibold text-[#464775] hover:bg-[#EDE9FE]"
              title="Виртуальная таблица на 100 000 строк (Web Worker, 60 fps)"
            >
              <Zap className="h-3.5 w-3.5" />
              <span>Excel 100K</span>
            </button>
            <button
              type="button"
              disabled={isScanningReceipt}
              onClick={() => receiptInputRef.current?.click()}
              className="inline-flex items-center gap-1 rounded border border-[#107C41]/40 bg-[#F0FDF4] px-2.5 py-1.5 font-semibold text-[#107C41] hover:bg-[#DCFCE7] disabled:opacity-60"
              title="Офлайн OCR фото чека или текстовой выписки (Tesseract) → таблица Excel с категориями"
            >
              <ScanText className="h-3.5 w-3.5" />
              <span>{isScanningReceipt ? 'OCR чека...' : 'OCR чека → Лист'}</span>
            </button>
            <button
              type="button"
              onClick={() => {
                setNoteDraft(cellNotes[`${activeSheet.id}:${selectedCell}`] || '');
                setShowNoteEditor((v) => !v);
              }}
              aria-pressed={showNoteEditor}
              className={`inline-flex items-center gap-1 rounded px-2.5 py-1.5 font-medium ${
                showNoteEditor ? 'bg-[#ECFDF5] text-[#107C41] font-semibold' : 'text-[#334155] hover:bg-[#F3F4F6]'
              }`}
            >
              <MessageSquarePlus className="h-3.5 w-3.5" />
              <span>Примечание</span>
            </button>
            <button
              type="button"
              onClick={() => {
                const parsed = parseCellRef(selectedCell);
                const colL = parsed ? colIndexToLetter(parsed.col) : 'B';
                const existing = columnValidations[`${activeSheet.id}:${colL}`] || [];
                setValidationDraft(existing.join(', '));
                setShowValidationBar((v) => !v);
              }}
              aria-pressed={showValidationBar}
              className={`inline-flex items-center gap-1 rounded px-2.5 py-1.5 font-medium ${
                showValidationBar ? 'bg-[#ECFDF5] text-[#107C41] font-semibold' : 'text-[#334155] hover:bg-[#F3F4F6]'
              }`}
            >
              <ListChecks className="h-3.5 w-3.5 text-[#107C41]" />
              <span>Список (Валидация)</span>
            </button>
            <button
              type="button"
              onClick={() => setShowSparklines((v) => !v)}
              aria-pressed={showSparklines}
              className={`inline-flex items-center gap-1 rounded px-2.5 py-1.5 font-medium ${
                showSparklines ? 'bg-[#ECFDF5] text-[#107C41] font-semibold' : 'text-[#334155] hover:bg-[#F3F4F6]'
              }`}
            >
              <Activity className="h-3.5 w-3.5 text-[#107C41]" />
              <span>Спарклайны</span>
            </button>
            <button
              type="button"
              onClick={() => setShowTextToColsBar((v) => !v)}
              aria-pressed={showTextToColsBar}
              title="Разделить текст столбца по разделителю на несколько столбцов"
              className={`inline-flex items-center gap-1 rounded px-2 py-1.5 font-medium ${
                showTextToColsBar ? 'bg-[#ECFDF5] text-[#107C41] font-semibold' : 'text-[#334155] hover:bg-[#F3F4F6]'
              }`}
            >
              <Columns3 className="h-3.5 w-3.5 text-[#107C41]" />
              <span>Текст по столбцам</span>
            </button>
            <button
              type="button"
              onClick={() => setHighlightDuplicates((v) => !v)}
              aria-pressed={highlightDuplicates}
              title="Подсветить повторяющиеся значения в таблице"
              className={`inline-flex items-center gap-1 rounded px-2 py-1.5 font-medium ${
                highlightDuplicates ? 'bg-[#FFE4E6] text-[#BE123C] font-semibold' : 'text-[#334155] hover:bg-[#F3F4F6]'
              }`}
            >
              <Highlighter className="h-3.5 w-3.5" />
              <span>Дубликаты</span>
            </button>
            <button
              type="button"
              onClick={() => setShowScenariosBar((v) => !v)}
              aria-pressed={showScenariosBar}
              className={`inline-flex items-center gap-1 rounded px-2 py-1.5 font-medium ${
                showScenariosBar ? 'bg-[#ECFDF5] text-[#107C41] font-semibold' : 'text-[#334155] hover:bg-[#F3F4F6]'
              }`}
            >
              <Layers className="h-3.5 w-3.5 text-[#107C41]" />
              <span>Сценарии What-If</span>
            </button>
            <button
              type="button"
              onClick={handleInsertSubtotals}
              title="Сгруппировать по категориям и рассчитать промежуточные итоги"
              className="inline-flex items-center gap-1 rounded px-2 py-1.5 font-medium text-[#334155] hover:bg-[#F3F4F6]"
            >
              <Sigma className="h-3.5 w-3.5 text-[#107C41]" />
              <span>Подытоги</span>
            </button>
            <button
              type="button"
              onClick={() => setShowMacrosBar((v) => !v)}
              aria-pressed={showMacrosBar}
              className={`inline-flex items-center gap-1 rounded px-2 py-1.5 font-medium ${
                showMacrosBar ? 'bg-[#ECFDF5] text-[#107C41] font-semibold' : 'text-[#334155] hover:bg-[#F3F4F6]'
              }`}
            >
              <Play className="h-3.5 w-3.5 text-[#107C41]" />
              <span>Макросы</span>
            </button>
            <button
              type="button"
              onClick={handleTransposeActiveTable}
              title="Поменять строки и столбцы местами на новом листе"
              className="inline-flex items-center gap-1 rounded px-2 py-1.5 font-medium text-[#334155] hover:bg-[#F3F4F6]"
            >
              <ArrowLeftRight className="h-3.5 w-3.5 text-[#107C41]" />
              <span>Транспонировать</span>
            </button>
            <button
              type="button"
              onClick={handleExportJson}
              className="inline-flex items-center gap-1 rounded border border-[#CBD5E1] bg-white px-2 py-1.5 font-medium text-[#334155] hover:bg-[#F3F4F6]"
            >
              <FileJson className="h-3.5 w-3.5 text-[#107C41]" />
              <span>JSON</span>
            </button>
          </>
        )}

        {ribbonTab === 'Вид' && (
          <>
            <button
              type="button"
              onClick={() => setFreezeHeader((v) => !v)}
              aria-pressed={freezeHeader}
              className={`inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium ${
                freezeHeader ? 'bg-[#ECFDF5] text-[#107C41] font-semibold' : 'text-[#334155] hover:bg-[#F3F4F6]'
              }`}
            >
              <Lock className="h-3.5 w-3.5" />
              <span>Закрепить шапку</span>
            </button>
            <button
              type="button"
              onClick={() => setFreezeFirstCol((v) => !v)}
              aria-pressed={freezeFirstCol}
              className={`inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium ${
                freezeFirstCol ? 'bg-[#ECFDF5] text-[#107C41] font-semibold' : 'text-[#334155] hover:bg-[#F3F4F6]'
              }`}
            >
              <Lock className="h-3.5 w-3.5" />
              <span>Закрепить столбец A</span>
            </button>
            <button
              type="button"
              onClick={() => setShowGridlines((v) => !v)}
              aria-pressed={showGridlines}
              className={`rounded px-2.5 py-1.5 font-medium ${
                showGridlines ? 'bg-[#ECFDF5] text-[#107C41] font-semibold' : 'text-[#334155] hover:bg-[#F3F4F6]'
              }`}
            >
              Линии сетки
            </button>
            <button
              type="button"
              onClick={() => setShowFormulasMode((v) => !v)}
              aria-pressed={showFormulasMode}
              className={`inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium ${
                showFormulasMode ? 'bg-[#ECFDF5] text-[#107C41] font-semibold' : 'text-[#334155] hover:bg-[#F3F4F6]'
              }`}
            >
              <Code2 className="h-3.5 w-3.5" />
              <span>Показать формулы (Ctrl+~)</span>
            </button>
            <button
              type="button"
              onClick={() => setShowDataBars((v) => !v)}
              aria-pressed={showDataBars}
              className={`rounded px-2.5 py-1.5 font-medium ${
                showDataBars ? 'bg-[#ECFDF5] text-[#107C41] font-semibold' : 'text-[#334155] hover:bg-[#F3F4F6]'
              }`}
            >
              Гистограммы в ячейках
            </button>
            <button
              type="button"
              onClick={() => setShowSparklines((v) => !v)}
              aria-pressed={showSparklines}
              className={`inline-flex items-center gap-1 rounded px-2.5 py-1.5 font-medium ${
                showSparklines ? 'bg-[#ECFDF5] text-[#107C41] font-semibold' : 'text-[#334155] hover:bg-[#F3F4F6]'
              }`}
            >
              <Activity className="h-3.5 w-3.5" />
              <span>Спарклайны строк</span>
            </button>
            <button
              type="button"
              onClick={() => {
                const nextLocked = !isActiveSheetProtected;
                setProtectedSheets((prev) => ({ ...prev, [activeSheet.id]: nextLocked }));
                onNotify(
                  nextLocked
                    ? `Лист «${activeSheet.name}» защищён от случайного редактирования.`
                    : `Защита листа «${activeSheet.name}» снята.`
                );
              }}
              aria-pressed={isActiveSheetProtected}
              className={`inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium ${
                isActiveSheetProtected
                  ? 'bg-[#FEF2F2] text-[#B91C1C] font-semibold border border-[#FECACA]'
                  : 'text-[#334155] hover:bg-[#F3F4F6]'
              }`}
            >
              {isActiveSheetProtected ? <Lock className="h-3.5 w-3.5" /> : <Unlock className="h-3.5 w-3.5" />}
              <span>{isActiveSheetProtected ? 'Снять защиту листа' : 'Защита листа'}</span>
            </button>
            <button
              type="button"
              onClick={() => setShowChart((v) => !v)}
              className="rounded px-2.5 py-1.5 font-medium text-[#334155] hover:bg-[#F3F4F6]"
            >
              {showChart ? 'Скрыть диаграмму' : 'Показать диаграмму'}
            </button>
          </>
        )}
      </div>

      {/* Inline Named Ranges Manager Bar */}
      {showNamedRanges && (
        <div className="no-print flex flex-wrap items-center gap-2 border-b border-[#CBD5E1] bg-[#ECFDF5]/60 px-3 py-1.5 text-xs">
          <span className="font-semibold text-[#107C41]">Имена диапазонов:</span>
          {Object.entries(namedRanges).map(([name, range]) => (
            <span
              key={name}
              className="inline-flex items-center gap-1 rounded border border-[#A7F3D0] bg-white px-2 py-0.5 font-mono text-[11px]"
            >
              <button
                type="button"
                onClick={() => handleCellChange(selectedCell, `=SUM(${name})`)}
                title={`Вставить =SUM(${name}) в ${selectedCell}`}
                className="font-semibold text-[#107C41] hover:underline"
              >
                {name}
              </button>
              <span className="text-[#64748B]">= {range}</span>
              <button
                type="button"
                onClick={() =>
                  setNamedRanges((prev) => {
                    const next = { ...prev };
                    delete next[name];
                    return next;
                  })
                }
                aria-label={`Удалить имя ${name}`}
                className="text-[#94A3B8] hover:text-[#DC2626]"
              >
                <X className="h-3 w-3" />
              </button>
            </span>
          ))}
          <input
            type="text"
            value={newRangeName}
            onChange={(e) => setNewRangeName(e.target.value)}
            placeholder="Имя (напр. Итог)"
            className="w-28 rounded border border-[#CBD5E1] bg-white px-2 py-0.5 text-xs"
          />
          <input
            type="text"
            value={newRangeRef}
            onChange={(e) => setNewRangeRef(e.target.value)}
            placeholder="C2:C6"
            className="w-20 rounded border border-[#CBD5E1] bg-white px-2 py-0.5 font-mono text-xs"
          />
          <button
            type="button"
            onClick={() => {
              if (!newRangeName.trim() || !newRangeRef.trim()) return;
              setNamedRanges((prev) => ({
                ...prev,
                [newRangeName.trim()]: newRangeRef.trim().toUpperCase(),
              }));
              onNotify(`Создан именованный диапазон «${newRangeName.trim()}» = ${newRangeRef.trim().toUpperCase()}.`);
              setNewRangeName('');
              setNewRangeRef('');
            }}
            className="rounded bg-[#107C41] px-2 py-0.5 font-semibold text-white hover:bg-[#0D6534]"
          >
            Добавить
          </button>
        </div>
      )}

      {/* Inline Excel Find & Replace Bar */}
      {showFindBar && (
        <div className="no-print flex flex-wrap items-center gap-2 border-b border-[#CBD5E1] bg-[#ECFDF5]/60 px-3 py-1.5 text-xs">
          <input
            type="text"
            value={findQuery}
            onChange={(e) => setFindQuery(e.target.value)}
            placeholder="Найти в ячейках..."
            className="w-44 rounded border border-[#CBD5E1] bg-white px-2 py-1 text-xs"
          />
          <input
            type="text"
            value={replaceQuery}
            onChange={(e) => setReplaceQuery(e.target.value)}
            placeholder="Заменить на..."
            className="w-44 rounded border border-[#CBD5E1] bg-white px-2 py-1 text-xs"
          />
          <button
            type="button"
            onClick={handleFindReplaceExcel}
            className="rounded bg-[#107C41] px-2.5 py-1 font-semibold text-white hover:bg-[#0D6534]"
          >
            Заменить всё
          </button>
          <button
            type="button"
            onClick={() => {
              setShowFindBar(false);
              setFindQuery('');
            }}
            aria-label="Закрыть поиск Excel"
            className="ml-auto rounded p-1 text-[#525C6E] hover:bg-white"
          >
            <X className="h-3.5 w-3.5" />
          </button>
        </div>
      )}

      {/* Inline Cell Note Editor */}
      {showNoteEditor && (
        <div className="no-print flex flex-wrap items-center gap-2 border-b border-[#CBD5E1] bg-[#FFFBEB] px-3 py-1.5 text-xs">
          <span className="font-semibold text-[#92400E]">Примечание для {selectedCell}:</span>
          <input
            type="text"
            value={noteDraft}
            onChange={(e) => setNoteDraft(e.target.value)}
            placeholder="Комментарий к ячейке..."
            className="min-w-[220px] flex-1 rounded border border-[#F59E0B]/50 bg-white px-2 py-1 text-xs"
          />
          <button
            type="button"
            onClick={() => {
              const key = `${activeSheet.id}:${selectedCell}`;
              setCellNotes((prev) => {
                const next = { ...prev };
                if (noteDraft.trim()) next[key] = noteDraft.trim();
                else delete next[key];
                return next;
              });
              setShowNoteEditor(false);
              onNotify(noteDraft.trim() ? `Примечание сохранено для ${selectedCell}.` : `Примечание удалено из ${selectedCell}.`);
            }}
            className="rounded bg-[#107C41] px-2.5 py-1 font-semibold text-white hover:bg-[#0D6534]"
          >
            Сохранить
          </button>
          <button
            type="button"
            onClick={() => setShowNoteEditor(false)}
            aria-label="Закрыть примечание"
            className="rounded p-1 text-[#525C6E] hover:bg-white"
          >
            <X className="h-3.5 w-3.5" />
          </button>
        </div>
      )}

      {/* Inline Data Validation Dropdown List Editor */}
      {showValidationBar && (
        <div className="no-print flex flex-wrap items-center gap-2 border-b border-[#CBD5E1] bg-[#ECFDF5]/70 px-3 py-1.5 text-xs">
          <span className="font-semibold text-[#107C41]">
            Выпадающий список для столбца {colIndexToLetter(parseCellRef(selectedCell)?.col ?? 1)}:
          </span>
          <input
            type="text"
            value={validationDraft}
            onChange={(e) => setValidationDraft(e.target.value)}
            placeholder="Значения через запятую (напр. В работе, Готово, Пауза)"
            className="min-w-[240px] flex-1 rounded border border-[#107C41]/40 bg-white px-2 py-1 text-xs"
          />
          <button
            type="button"
            onClick={() => {
              const colL = colIndexToLetter(parseCellRef(selectedCell)?.col ?? 1);
              const key = `${activeSheet.id}:${colL}`;
              const items = validationDraft
                .split(',')
                .map((s) => s.trim())
                .filter(Boolean);
              setColumnValidations((prev) => {
                const next = { ...prev };
                if (items.length > 0) next[key] = items;
                else delete next[key];
                return next;
              });
              setShowValidationBar(false);
              onNotify(
                items.length > 0
                  ? `Включён выпадающий список (${items.length} знач.) для столбца ${colL}.`
                  : `Валидация столбца ${colL} отключена.`
              );
            }}
            className="rounded bg-[#107C41] px-2.5 py-1 font-semibold text-white hover:bg-[#0D6534]"
          >
            Применить
          </button>
          <button
            type="button"
            onClick={() => setShowValidationBar(false)}
            aria-label="Закрыть панель валидации"
            className="rounded p-1 text-[#525C6E] hover:bg-white"
          >
            <X className="h-3.5 w-3.5" />
          </button>
        </div>
      )}

      {/* Inline Text-to-Columns Bar */}
      {showTextToColsBar && (
        <div className="no-print flex flex-wrap items-center gap-2 border-b border-[#CBD5E1] bg-[#F0FDF4] px-3 py-1.5 text-xs">
          <span className="font-semibold text-[#107C41]">
            Текст по столбцам (столбец {colIndexToLetter(parseCellRef(selectedCell)?.col ?? 0)}):
          </span>
          <div className="flex items-center gap-1">
            {[
              { label: 'Запятая (,)', val: ',' },
              { label: 'Точка с запятой (;)', val: ';' },
              { label: 'Черта (|)', val: '|' },
              { label: 'Пробел', val: ' ' },
              { label: 'Tab', val: '\\t' },
            ].map((opt) => (
              <button
                key={opt.label}
                type="button"
                onClick={() => setSplitDelimiter(opt.val)}
                className={`rounded border px-2 py-0.5 text-[11px] font-medium ${
                  splitDelimiter === opt.val
                    ? 'border-[#107C41] bg-[#107C41] text-white'
                    : 'border-[#CBD5E1] bg-white text-[#334155] hover:bg-[#F8FAFC]'
                }`}
              >
                {opt.label}
              </button>
            ))}
          </div>
          <input
            type="text"
            value={splitDelimiter}
            onChange={(e) => setSplitDelimiter(e.target.value)}
            aria-label="Свой разделитель"
            placeholder="Свой"
            className="w-16 rounded border border-[#CBD5E1] bg-white px-2 py-0.5 text-center font-mono text-xs"
          />
          <button
            type="button"
            onClick={handleTextToColumns}
            className="rounded bg-[#107C41] px-2.5 py-1 font-semibold text-white hover:bg-[#0D6534]"
          >
            Разделить
          </button>
          <button
            type="button"
            onClick={() => setShowTextToColsBar(false)}
            aria-label="Закрыть текст по столбцам"
            className="ml-auto rounded p-1 text-[#525C6E] hover:bg-white"
          >
            <X className="h-3.5 w-3.5" />
          </button>
        </div>
      )}

      {/* Inline What-If Scenarios Manager Bar */}
      {showScenariosBar && (
        <div className="no-print flex flex-wrap items-center gap-2 border-b border-[#CBD5E1] bg-[#ECFDF5]/70 px-3 py-1.5 text-xs">
          <span className="font-semibold text-[#107C41]">Сценарии What-If:</span>
          <button
            type="button"
            onClick={() => handleApplyScenarioMultiplier('Оптимистичный +20%', 1.2)}
            className="rounded border border-[#107C41]/40 bg-white px-2 py-0.5 font-medium text-[#107C41] hover:bg-[#D1FAE5]"
          >
            +20% Оптимистичный
          </button>
          <button
            type="button"
            onClick={() => handleApplyScenarioMultiplier('Пессимистичный −15%', 0.85)}
            className="rounded border border-[#CBD5E1] bg-white px-2 py-0.5 font-medium text-[#B45309] hover:bg-[#FEF3C7]"
          >
            −15% Стресс-тест
          </button>
          {scenarios.map((sc) => (
            <button
              key={sc.id}
              type="button"
              onClick={() => {
                mutateGrid(() => ({ ...sc.grid }));
                onNotify(`Загружен сохранённый сценарий «${sc.name}».`);
              }}
              className="rounded border border-[#A7F3D0] bg-white px-2 py-0.5 font-semibold text-[#1E2430] hover:bg-[#ECFDF5]"
            >
              ↺ {sc.name}
            </button>
          ))}
          <input
            type="text"
            value={scenarioNameDraft}
            onChange={(e) => setScenarioNameDraft(e.target.value)}
            placeholder="Имя снимка..."
            className="w-28 rounded border border-[#CBD5E1] bg-white px-2 py-0.5 text-xs"
          />
          <button
            type="button"
            onClick={() => {
              const name = scenarioNameDraft.trim() || `Сценарий ${scenarios.length + 1}`;
              setScenarios((prev) => [...prev, { id: `sc-${Date.now()}`, name, grid: { ...grid } }]);
              setScenarioNameDraft('');
              onNotify(`Текущая таблица сохранена как сценарий «${name}».`);
            }}
            className="rounded bg-[#107C41] px-2.5 py-0.5 font-semibold text-white hover:bg-[#0D6534]"
          >
            Сохранить снимок
          </button>
          <button
            type="button"
            onClick={() => setShowScenariosBar(false)}
            aria-label="Закрыть сценарии"
            className="ml-auto rounded p-1 text-[#525C6E] hover:bg-white"
          >
            <X className="h-3.5 w-3.5" />
          </button>
        </div>
      )}

      {/* Inline Quick Macros Runner Bar */}
      {showMacrosBar && (
        <div className="no-print flex flex-wrap items-center gap-2 border-b border-[#CBD5E1] bg-[#F8FAFC] px-3 py-1.5 text-xs">
          <span className="font-semibold text-[#107C41]">Встроенные макросы:</span>
          <button
            type="button"
            onClick={() => handleRunMacro('trim')}
            className="rounded border border-[#CBD5E1] bg-white px-2.5 py-0.5 font-medium text-[#1E2430] hover:bg-[#ECFDF5]"
          >
            Очистить пробелы (TRIM)
          </button>
          <button
            type="button"
            onClick={() => handleRunMacro('round')}
            className="rounded border border-[#CBD5E1] bg-white px-2.5 py-0.5 font-medium text-[#1E2430] hover:bg-[#ECFDF5]"
          >
            Округлить все числа
          </button>
          <button
            type="button"
            onClick={() => handleRunMacro('vat20')}
            className="rounded border border-[#CBD5E1] bg-white px-2.5 py-0.5 font-medium text-[#1E2430] hover:bg-[#ECFDF5]"
          >
            Начислить НДС +20%
          </button>
          <button
            type="button"
            onClick={() => handleRunMacro('compact')}
            className="rounded border border-[#CBD5E1] bg-white px-2.5 py-0.5 font-medium text-[#1E2430] hover:bg-[#ECFDF5]"
          >
            Удалить пустые строки
          </button>
          <button
            type="button"
            onClick={() => setShowMacrosBar(false)}
            aria-label="Закрыть макросы"
            className="ml-auto rounded p-1 text-[#525C6E] hover:bg-white"
          >
            <X className="h-3.5 w-3.5" />
          </button>
        </div>
      )}

      {/* Formula Bar with Interactive fx Library Button & Live 450+ EN/RU Autocomplete (HyperFormula) */}
      <div className="relative flex items-center gap-2 border-b border-[#D8DDE6] dark:border-[#334155] bg-[#F8FAFC] dark:bg-[#1E293B] px-3 py-1.5 text-xs">
        <span className="w-16 shrink-0 rounded border border-[#CBD5E1] dark:border-[#334155] bg-white dark:bg-[#0F172A] px-2 py-1 text-center font-mono text-xs font-semibold text-[#107C41] dark:text-[#34D399]">
          {rangeAnchor && rangeAnchor !== selectedCell ? `${rangeAnchor}:${selectedCell}` : selectedCell}
        </span>
        <button
          type="button"
          onClick={() => setShowFormulaLibrary(true)}
          title={`Открыть полный каталог формул (${MERGED_EXCEL_FUNCTION_CATALOG.length} функций, HyperFormula + EN/RU)`}
          className="rounded border border-[#CBD5E1] dark:border-[#334155] bg-white dark:bg-[#0F172A] px-2 py-1 font-mono italic font-bold text-[#107C41] dark:text-[#34D399] hover:bg-[#ECFDF5] dark:hover:bg-[#334155]"
        >
          fx
        </button>
        <div className="relative flex-1">
          <input
            type="text"
            value={rawFormula}
            onChange={(e) => handleCellChange(selectedCell, e.target.value)}
            placeholder="Значение или формула EN/RU (=SUM, =СУММ, =ВПР, =XLOOKUP, =ПЛТ, =IRR, =CONVERT...)"
            aria-label="Строка формул Excel"
            className="w-full rounded border border-[#CBD5E1] dark:border-[#334155] bg-white dark:bg-[#0F172A] px-2.5 py-1 font-mono text-xs text-[#1E2430] dark:text-[#F1F5F9] placeholder:text-[#94A3B8] focus:border-[#107C41] dark:focus:border-[#10B981] focus:outline-none"
          />
          {autocompleteSuggestions.length > 0 && (
            <div className="absolute left-0 top-full z-30 mt-1 w-full max-w-md rounded-md border border-[#CBD5E1] dark:border-[#334155] bg-white dark:bg-[#1E293B] shadow-lg">
              {autocompleteSuggestions.map((fn) => (
                <button
                  key={fn.name}
                  type="button"
                  onMouseDown={(e) => {
                    e.preventDefault();
                    handleCellChange(selectedCell, fn.example);
                  }}
                  className="flex w-full items-center justify-between gap-3 px-3 py-1.5 text-left text-xs hover:bg-[#ECFDF5] dark:hover:bg-[#334155]"
                >
                  <span className="font-mono font-semibold text-[#107C41] dark:text-[#34D399]">{fn.signature}</span>
                  <span className="truncate text-[11px] text-[#525C6E] dark:text-[#CBD5E1]">{fn.description}</span>
                </button>
              ))}
            </div>
          )}
        </div>
        {rawFormula.startsWith('=') && onAskAiAboutCell && (
          <button
            type="button"
            onClick={() =>
              onAskAiAboutCell(
                `Объясни формулу в ячейке ${selectedCell}: ${rawFormula} (текущий результат: ${evaluateCellValue(selectedCell, grid, new Set(), namedRanges)}). Если есть ошибка или способ улучшить, предложи исправленную формулу.`
              )
            }
            title="Объяснить или проверить формулу через ИИ Copilot"
            className="inline-flex items-center gap-1 rounded border border-[#107C41]/40 bg-[#ECFDF5] dark:bg-[#064E3B]/50 px-2 py-1 text-[11px] font-semibold text-[#107C41] dark:text-[#34D399] hover:bg-[#D1FAE5] dark:hover:bg-[#064E3B] shrink-0"
          >
            <Sparkles className="h-3 w-3" />
            <span className="hidden sm:inline">ИИ-разбор</span>
          </button>
        )}
        <button
          type="button"
          onClick={() => setHighlightPrecedents((v) => !v)}
          title="Подсветка влияющих ячеек формулы"
          aria-pressed={highlightPrecedents}
          className={`rounded px-2 py-1 text-[11px] font-medium shrink-0 ${
            highlightPrecedents
              ? 'bg-[#EFF6FF] dark:bg-[#1E3A8A]/50 text-[#185ABD] dark:text-[#93C5FD]'
              : 'text-[#64748B] dark:text-[#94A3B8] hover:bg-[#E2E5EC] dark:hover:bg-[#334155]'
          }`}
        >
          Связи
        </button>
        <button
          type="button"
          onClick={() => handleCellChange(selectedCell, '')}
          title="Очистить ячейку"
          aria-label="Очистить ячейку"
          className="rounded p-1.5 text-[#64748B] dark:text-[#94A3B8] hover:bg-[#E2E5EC] dark:hover:bg-[#334155]"
        >
          <Eraser className="h-3.5 w-3.5" />
        </button>
      </div>

      {/* Main Full-Bleed Spreadsheet Grid with Resizable Columns, Data Bars & Formula View */}
      <div
        className={`flex-1 overflow-auto bg-white dark:bg-[#0F172A] pb-16 md:pb-0 ${
          showChart ? 'max-h-[340px]' : ''
        }`}
      >
        <table className="border-collapse text-xs" style={{ minWidth: '100%' }}>
          <thead>
            <tr className={`bg-[#F1F5F9] dark:bg-[#1E293B] text-[#525C6E] dark:text-[#CBD5E1] ${freezeHeader ? 'sticky top-0 z-20' : ''}`}>
              <th className="w-10 border border-[#CBD5E1] dark:border-[#334155] bg-[#E8ECF2] dark:bg-[#0F172A] py-1.5 text-center font-mono text-[11px]">
                #
              </th>
              {Array.from({ length: cols }).map((_, c) => (
                <th
                  key={c}
                  style={{ width: colWidths[c] ? `${colWidths[c]}px` : undefined, minWidth: colWidths[c] || 125 }}
                  className="relative border border-[#CBD5E1] dark:border-[#334155] py-1.5 text-center font-mono text-[11px] font-semibold select-none"
                >
                  {colIndexToLetter(c)}
                  <span
                    onMouseDown={(e) => {
                      e.preventDefault();
                      startResizeColumn(c, e.clientX);
                    }}
                    onDoubleClick={() => setColWidths((prev) => ({ ...prev, [c]: 150 }))}
                    title="Потяните для изменения ширины столбца"
                    className="absolute right-0 top-0 bottom-0 w-1.5 cursor-col-resize hover:bg-[#107C41]/40"
                  />
                </th>
              ))}
              {showSparklines && (
                <th className="w-24 min-w-[96px] border border-[#CBD5E1] dark:border-[#334155] bg-[#ECFDF5] dark:bg-[#064E3B]/40 py-1.5 text-center font-mono text-[11px] font-semibold text-[#107C41] dark:text-[#34D399] select-none">
                  Тренд
                </th>
              )}
            </tr>
          </thead>
          <tbody>
            {visibleRowIndices.map((r) => (
              <tr key={r} className={r === 1 && freezeHeader ? 'sticky top-[29px] z-10 bg-[#F8FAFC] dark:bg-[#1E293B]' : ''}>
                <td className="border border-[#CBD5E1] dark:border-[#334155] bg-[#F8FAFC] dark:bg-[#1E293B] py-1 text-center font-mono text-[11px] text-[#64748B] dark:text-[#94A3B8] select-none">
                  {r}
                </td>
                {Array.from({ length: cols }).map((_, c) => {
                  const ref = `${colIndexToLetter(c)}${r}`;
                  if (mergedCellMeta.hidden.has(ref)) return null;
                  const spanInfo = mergedCellMeta.spans.get(ref);
                  const isSelected = selectedCell === ref;
                  const isInRange = selectedRangeSet.has(ref);
                  const raw = grid[ref] ?? '';
                  const computed = evaluateCellValue(ref, grid, new Set(), namedRanges, gridEvalMemo);
                  const style = sheetStyles[ref] || {};
                  const displayVal =
                    isSelected || (showFormulasMode && raw.startsWith('='))
                      ? raw
                      : formatNumberValue(computed, style.numFmt);
                  const numVal = Number(computed);
                  const isNumeric = computed !== '' && !computed.startsWith('#') && Number.isFinite(numVal);

                  const isFindMatch =
                    findQuery.trim().length > 0 &&
                    (raw.toLowerCase().includes(findQuery.trim().toLowerCase()) ||
                      computed.toLowerCase().includes(findQuery.trim().toLowerCase()));

                  const isDuplicate =
                    highlightDuplicates &&
                    r >= 2 &&
                    computed.trim() !== '' &&
                    duplicateValueSet.has(computed.trim().toLowerCase());

                  let condBg = style.bg;
                  if (conditionalFmt && !condBg && r >= 2 && colIndexToLetter(c) === 'E' && isNumeric) {
                    condBg = numVal < 0 ? '#FEE2E2' : numVal > 0 ? '#ECFDF5' : undefined;
                  }
                  const maxColVal = colMaxNumeric[c];
                  if (heatMapMode && r >= 2 && isNumeric && maxColVal && !/^ИТОГО/i.test(evaluateCellValue(`A${r}`, grid, new Set(), namedRanges))) {
                    const ratio = Math.min(1, Math.max(0, Math.abs(numVal) / maxColVal));
                    condBg = ratio > 0.7 ? '#BBF7D0' : ratio > 0.35 ? '#FEF08A' : '#FFEDD5';
                  }
                  if (isDuplicate && !isSelected) {
                    condBg = '#FFE4E6';
                  }
                  if (isFindMatch && !isSelected) {
                    condBg = '#FEF08A';
                  }

                  const dataBarPct =
                    showDataBars && r >= 2 && isNumeric && maxColVal && !/^ИТОГО/i.test(evaluateCellValue(`A${r}`, grid, new Set(), namedRanges))
                      ? Math.min(100, Math.round((Math.abs(numVal) / maxColVal) * 100))
                      : 0;

                  const isPrecedent = precedentSet.has(ref) && !isSelected;
                  const cellNote = cellNotes[`${activeSheet.id}:${ref}`];

                  const hasLightFill = Boolean(condBg || (isInRange && !isSelected));
                  const defaultInkClass = hasLightFill
                    ? 'text-[#1E2430]'
                    : 'text-[#1E2430] dark:text-[#F1F5F9]';

                  const borderClass =
                    style.border === 'all'
                      ? 'border border-[#334155] dark:border-[#64748B]'
                      : style.border === 'outer'
                        ? 'border-2 border-[#0F172A] dark:border-[#94A3B8]'
                        : style.border === 'bottom-double'
                          ? `${showGridlines ? 'border border-[#E2E5EC] dark:border-[#1E293B]' : 'border border-transparent'} border-b-[3px] border-b-double border-b-[#0F172A] dark:border-b-[#94A3B8]`
                          : showGridlines
                            ? 'border border-[#E2E5EC] dark:border-[#1E293B]'
                            : 'border border-transparent';

                  return (
                    <td
                      key={ref}
                      colSpan={spanInfo?.colSpan}
                      rowSpan={spanInfo?.rowSpan}
                      title={cellNote ? `Примечание (${ref}): ${cellNote}` : undefined}
                      onClick={(e) => {
                        if (formatPainterStyle) {
                          setStylesBySheet((prev) => ({
                            ...prev,
                            [activeSheet.id]: {
                              ...(prev[activeSheet.id] || {}),
                              [ref]: { ...formatPainterStyle },
                            },
                          }));
                          setFormatPainterStyle(null);
                          onNotify(`Стиль применён к ячейке ${ref}.`);
                        }
                        if (e.shiftKey) {
                          setRangeAnchor((prev) => prev || selectedCell);
                          setSelectedCell(ref);
                        } else {
                          setRangeAnchor(null);
                          setSelectedCell(ref);
                        }
                      }}
                      style={{ backgroundColor: isInRange && !isSelected ? '#EFF6FF' : condBg }}
                      className={`relative p-0 transition-colors ${borderClass} ${
                        isSelected ? 'ring-2 ring-inset ring-[#107C41] dark:ring-[#10B981] bg-white dark:bg-[#1E293B] z-20' : ''
                      } ${isPrecedent ? 'ring-1 ring-inset ring-[#2563EB] bg-[#EFF6FF]/60 dark:bg-[#1E3A8A]/40' : ''} ${
                        freezeFirstCol && c === 0 ? 'sticky left-0 z-10 bg-white dark:bg-[#0F172A] shadow-[1px_0_0_#CBD5E1] dark:shadow-[1px_0_0_#334155]' : ''
                      }`}
                    >
                      {cellNote && (
                        <span
                          aria-hidden="true"
                          className="pointer-events-none absolute right-0 top-0 z-20 h-0 w-0 border-t-[7px] border-l-[7px] border-t-[#DC2626] border-l-transparent"
                        />
                      )}
                      {dataBarPct > 0 && !isSelected && (
                        <div
                          aria-hidden="true"
                          style={{ width: `${dataBarPct}%` }}
                          className={`pointer-events-none absolute inset-y-0.5 left-0.5 rounded-xs ${
                            numVal < 0 ? 'bg-[#FCA5A5]/40' : 'bg-[#6EE7B7]/40'
                          }`}
                        />
                      )}
                      {(() => {
                        const colLetter = colIndexToLetter(c);
                        const valOpts = r >= 2 && !raw.startsWith('=') ? columnValidations[`${activeSheet.id}:${colLetter}`] : undefined;
                        if (valOpts && valOpts.length > 0 && isSelected) {
                          return (
                            <select
                              value={valOpts.includes(raw) ? raw : ''}
                              onChange={(e) => handleCellChange(ref, e.target.value)}
                              aria-label={`Список значений для ${ref}`}
                              className="relative z-10 w-full bg-white dark:bg-[#1E293B] px-1.5 py-1.5 text-xs font-medium text-[#1E2430] dark:text-[#F1F5F9] focus:outline-none"
                            >
                              {!valOpts.includes(raw) && <option value="">{raw || 'Выберите...'}</option>}
                              {valOpts.map((opt) => (
                                <option key={opt} value={opt}>
                                  {opt}
                                </option>
                              ))}
                            </select>
                          );
                        }
                        if (style.wrap && !isSelected) {
                          return (
                            <div
                              onClick={() => setSelectedCell(ref)}
                              style={{
                                color: computed.startsWith('#') ? '#DC2626' : style.color,
                                fontWeight: style.bold ? 700 : undefined,
                                fontStyle: style.italic ? 'italic' : undefined,
                                textAlign: style.align || (isNumeric && !showFormulasMode ? 'right' : 'left'),
                              }}
                              className={`relative z-10 whitespace-pre-wrap break-words px-2 py-1.5 text-xs leading-snug tabular-nums ${defaultInkClass}`}
                            >
                              {displayVal}
                            </div>
                          );
                        }
                        return (
                          <input
                            type="text"
                            value={displayVal}
                            onFocus={() => setSelectedCell(ref)}
                            onChange={(e) => handleCellChange(ref, e.target.value)}
                            onKeyDown={(e) => handleCellKeyDown(e, r, c)}
                            onPaste={(e) => handlePasteTsv(e, r, c)}
                            aria-label={`Ячейка ${ref}`}
                            style={{
                              color: computed.startsWith('#') ? '#DC2626' : style.color,
                              fontWeight: style.bold ? 700 : undefined,
                              fontStyle: style.italic ? 'italic' : undefined,
                              textAlign: style.align || (isNumeric && !isSelected && !showFormulasMode ? 'right' : 'left'),
                            }}
                            className={`relative z-10 w-full bg-transparent px-2 py-1.5 text-xs focus:outline-none tabular-nums ${defaultInkClass} ${
                              raw.startsWith('=') && !isSelected ? 'font-medium' : ''
                            } ${showFormulasMode && raw.startsWith('=') ? 'font-mono text-[#185ABD] dark:text-[#60A5FA]' : ''}`}
                          />
                        );
                      })()}
                    </td>
                  );
                })}
                {showSparklines && (
                  <td className="border border-[#E2E5EC] bg-[#FAFCFB] px-2 py-1 text-center align-middle">
                    {r === 1 ? (
                      <span className="text-[10px] font-semibold text-[#107C41]">Спарклайн</span>
                    ) : (
                      (() => {
                        const rowNums: number[] = [];
                        for (let ci = 0; ci < cols; ci += 1) {
                          const v = evaluateCellValue(`${colIndexToLetter(ci)}${r}`, grid, new Set(), namedRanges);
                          const n = Number(v);
                          if (v !== '' && !v.startsWith('#') && Number.isFinite(n)) rowNums.push(n);
                        }
                        if (rowNums.length < 2) return <span className="text-[10px] text-[#94A3B8]">—</span>;
                        const minV = Math.min(...rowNums);
                        const maxV = Math.max(...rowNums);
                        const span = maxV - minV || 1;
                        const pts = rowNums
                          .map((v, idx) => {
                            const x = 4 + (idx / (rowNums.length - 1)) * 68;
                            const y = 18 - ((v - minV) / span) * 14;
                            return `${x.toFixed(1)},${y.toFixed(1)}`;
                          })
                          .join(' ');
                        const isUp = rowNums[rowNums.length - 1] >= rowNums[0];
                        return (
                          <svg width="76" height="22" viewBox="0 0 76 22" className="mx-auto block" aria-label={`Тренд строки ${r}`}>
                            <polyline
                              fill="none"
                              stroke={isUp ? '#107C41' : '#DC2626'}
                              strokeWidth="1.8"
                              strokeLinecap="round"
                              strokeLinejoin="round"
                              points={pts}
                            />
                            <circle
                              cx={72}
                              cy={18 - ((rowNums[rowNums.length - 1] - minV) / span) * 14}
                              r="2.2"
                              fill={isUp ? '#107C41' : '#DC2626'}
                            />
                          </svg>
                        );
                      })()
                    )}
                  </td>
                )}
              </tr>
            ))}
          </tbody>
        </table>
      </div>

      {/* Collapsible Live Chart.js Pro Analytics Panel */}
      {showChart && (
        <div className="border-t border-[#D8DDE6] bg-[#F8FAFC] p-4 space-y-3">
          <div className="flex items-center justify-between gap-2">
            <div>
              <h3 className="text-xs font-bold text-[#1E2430]">
                Интерактивные диаграммы Chart.js Pro — «{activeSheet.name}»
              </h3>
              <p className="text-[11px] text-[#64748B]">
                Движок Chart.js: 6 типов графиков (План vs Факт), живые подсказки, экспорт PNG и вставка на слайд PowerPoint
              </p>
            </div>
            <button
              type="button"
              onClick={() => setShowChart(false)}
              aria-label="Скрыть панель диаграмм"
              className="rounded border border-[#CBD5E1] bg-white p-1 text-[#475569] hover:bg-[#F1F5F9]"
            >
              <X className="h-3.5 w-3.5" />
            </button>
          </div>
          {proChartPoints.length > 0 ? (
            <ExcelChartJsPanel
              title={`Диаграмма: ${activeSheet.name}`}
              chartKind={proChartKind}
              onChangeKind={setProChartKind}
              points={proChartPoints}
              onExportToSlides={onSendChartImageToSlides}
              onNotify={onNotify}
            />
          ) : (
            <ExcelLiveChartCard
              sheetName={activeSheet.name}
              data={chartData}
              chartType={chartType}
              onChangeChartType={setChartType}
              formatValue={(val) => `${Number(val).toLocaleString('ru-RU')} ₽`}
              onClose={() => setShowChart(false)}
            />
          )}
        </div>
      )}

      {/* Multi-Sheet Bottom Bar */}
      <div className="no-print flex items-center gap-1 border-t border-[#D8DDE6] dark:border-[#334155] bg-[#F1F5F9] dark:bg-[#1E293B] px-2 py-1 text-xs overflow-x-auto">
        {sheets.map((sh) => {
          const active = sh.id === activeSheet.id;
          const isRenaming = renamingSheetId === sh.id;
          return (
            <div key={sh.id} className="inline-flex items-center shrink-0">
              {isRenaming ? (
                <input
                  type="text"
                  autoFocus
                  value={renameDraft}
                  onChange={(e) => setRenameDraft(e.target.value)}
                  onBlur={() => {
                    if (renameDraft.trim()) {
                      setSheets((prev) =>
                        prev.map((item) =>
                          item.id === sh.id ? { ...item, name: renameDraft.trim() } : item
                        )
                      );
                    }
                    setRenamingSheetId(null);
                  }}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') (e.target as HTMLInputElement).blur();
                    if (e.key === 'Escape') setRenamingSheetId(null);
                  }}
                  className="w-28 rounded border border-[#107C41] bg-white dark:bg-[#0F172A] px-2 py-0.5 text-xs font-semibold text-[#1E2430] dark:text-[#F1F5F9]"
                />
              ) : (
                <button
                  type="button"
                  onClick={() => setActiveSheetId(sh.id)}
                  onDoubleClick={() => {
                    setRenamingSheetId(sh.id);
                    setRenameDraft(sh.name);
                  }}
                  className={`inline-flex items-center gap-1 rounded-t px-3 py-1 font-medium transition-colors whitespace-nowrap ${
                    active
                      ? 'bg-white dark:bg-[#0F172A] text-[#107C41] dark:text-[#34D399] font-semibold border border-b-0 border-[#CBD5E1] dark:border-[#334155]'
                      : 'text-[#475569] dark:text-[#CBD5E1] hover:bg-white/60 dark:hover:bg-[#334155]'
                  }`}
                >
                  {protectedSheets[sh.id] && <Lock className="h-3 w-3 text-[#B91C1C]" />}
                  <span>{sh.name}</span>
                </button>
              )}
              {active && !isRenaming && (
                <button
                  type="button"
                  onClick={() => {
                    setRenamingSheetId(sh.id);
                    setRenameDraft(sh.name);
                  }}
                  aria-label="Переименовать лист"
                  className="ml-0.5 rounded p-1 text-[#64748B] dark:text-[#94A3B8] hover:bg-white dark:hover:bg-[#334155]"
                >
                  <Pencil className="h-3 w-3" />
                </button>
              )}
            </div>
          );
        })}

        <button
          type="button"
          onClick={() => {
            const id = `sheet-${Date.now()}`;
            setSheets((prev) => [
              ...prev,
              { id, name: `Лист ${prev.length + 1}`, grid: { A1: 'Наименование', B1: 'Значение' } },
            ]);
            setActiveSheetId(id);
          }}
          className="inline-flex items-center gap-1 rounded px-2 py-1 font-medium text-[#334155] dark:text-[#CBD5E1] hover:bg-white dark:hover:bg-[#334155] whitespace-nowrap shrink-0"
        >
          <Plus className="h-3.5 w-3.5" />
          <span>Лист</span>
        </button>

        {sheets.length > 1 && (
          <button
            type="button"
            onClick={() => {
              const remaining = sheets.filter((s) => s.id !== activeSheet.id);
              setSheets(remaining);
              setActiveSheetId(remaining[0].id);
            }}
            className="ml-auto inline-flex items-center gap-1 rounded px-2 py-1 text-[11px] text-[#64748B] dark:text-[#94A3B8] hover:bg-[#FEF2F2] dark:hover:bg-[#450A0A]/50 hover:text-[#B91C1C] dark:hover:text-[#FCA5A5] whitespace-nowrap shrink-0"
          >
            <Trash2 className="h-3 w-3" />
            <span>Удалить лист</span>
          </button>
        )}
      </div>

      {/* MS Excel Bottom Status Bar with Live Range Aggregations */}
      <div className="no-print hidden md:flex flex-wrap items-center justify-between gap-2 border-t border-[#D8DDE6] dark:border-[#334155] bg-[#F8FAFC] dark:bg-[#1E293B] px-4 py-1.5 text-[11px] text-[#525C6E] dark:text-[#CBD5E1]">
        <div className="flex items-center gap-3 font-mono tabular-nums">
          <span>Листов: {sheets.length}</span>
          <span>·</span>
          <span>Сетка: {rows}×{cols}</span>
          <span>·</span>
          <span>{MERGED_EXCEL_FUNCTION_CATALOG.length} формул (HyperFormula)</span>
          {isActiveSheetProtected && (
            <>
              <span>·</span>
              <span className="font-semibold text-[#B91C1C] dark:text-[#FCA5A5]">Лист защищён</span>
            </>
          )}
          {showFormulasMode && (
            <>
              <span>·</span>
              <span className="font-semibold text-[#185ABD] dark:text-[#60A5FA]">Режим аудита формул</span>
            </>
          )}
        </div>
        {rangeSummary && (
          <div className="flex items-center gap-3 font-mono tabular-nums text-[#107C41] dark:text-[#34D399] font-semibold">
            <span>Сумма: {rangeSummary.sum.toLocaleString('ru-RU')}</span>
            <span>Среднее: {Number(rangeSummary.avg.toFixed(2)).toLocaleString('ru-RU')}</span>
            <span>Мин/Макс: {rangeSummary.min.toLocaleString('ru-RU')} / {rangeSummary.max.toLocaleString('ru-RU')}</span>
            <span>Кол-во: {rangeSummary.count}</span>
          </div>
        )}
      </div>

      {/* Interactive 450+ Excel Formula Library Modal (HyperFormula + Excel 365) */}
      {showFormulaLibrary && (
        <div
          role="dialog"
          aria-modal="true"
          aria-label="Каталог формул OmniExcel"
          onClick={(e) => {
            if (e.target === e.currentTarget) setShowFormulaLibrary(false);
          }}
          onKeyDown={(e) => {
            if (e.key === 'Escape') setShowFormulaLibrary(false);
          }}
          className="fixed inset-0 z-50 flex items-center justify-center bg-black/45 p-4"
        >
          <div className="flex max-h-[85vh] w-full max-w-3xl flex-col overflow-hidden rounded-lg border border-[#CBD5E1] bg-white text-[#1E2430] shadow-2xl">
            <div className="flex items-center justify-between border-b border-[#E2E8F0] bg-[#ECFDF5] px-4 py-3">
              <div className="flex items-center gap-2">
                <BookOpen className="h-4 w-4 text-[#107C41]" />
                <h2 className="text-sm font-bold text-[#107C41]">
                  Библиотека формул OmniExcel ({MERGED_EXCEL_FUNCTION_CATALOG.length} функций · HyperFormula)
                </h2>
              </div>
              <button
                type="button"
                onClick={() => setShowFormulaLibrary(false)}
                aria-label="Закрыть каталог формул"
                className="rounded p-1 hover:bg-white"
              >
                <X className="h-4 w-4" />
              </button>
            </div>
            <div className="border-b border-[#E2E8F0] bg-[#F8FAFC] p-3 space-y-2">
              <input
                type="text"
                autoFocus
                value={formulaSearch}
                onChange={(e) => setFormulaSearch(e.target.value)}
                placeholder="Поиск функции (например: XLOOKUP, IRR, FORECAST, NETWORKDAYS, CORREL)..."
                className="w-full rounded border border-[#CBD5E1] bg-white px-3 py-1.5 text-xs focus:border-[#107C41] focus:outline-none"
              />
              <div className="flex flex-wrap gap-1">
                {(
                  [
                    'Все',
                    'Математика',
                    'Статистика',
                    'Финансы',
                    'Поиск и ссылки',
                    'Логика',
                    'Текст',
                    'Дата и время',
                    'Информация',
                    'Инженерные',
                  ] as const
                ).map((cat) => (
                  <button
                    key={cat}
                    type="button"
                    onClick={() => setFormulaCategory(cat)}
                    className={`rounded px-2 py-1 text-[11px] font-medium ${
                      formulaCategory === cat
                        ? 'bg-[#107C41] text-white font-semibold'
                        : 'border border-[#CBD5E1] bg-white text-[#334155] hover:bg-[#ECFDF5]'
                    }`}
                  >
                    {cat}
                  </button>
                ))}
              </div>
            </div>
            <div className="flex-1 overflow-y-auto divide-y divide-[#EEF1F5]">
              {filteredFormulaCatalog.map((fn) => (
                <div
                  key={fn.name}
                  className="flex flex-wrap items-center justify-between gap-2 px-4 py-2.5 text-xs hover:bg-[#F8FAFC]"
                >
                  <div className="min-w-0 flex-1">
                    <div className="flex items-center gap-2">
                      <span className="font-mono font-bold text-[#107C41]">{fn.signature}</span>
                      <span className="text-[11px] text-[#64748B]">· {fn.category}</span>
                    </div>
                    <div className="mt-0.5 text-[11px] text-[#475569]">{fn.description}</div>
                  </div>
                  <button
                    type="button"
                    onClick={() => {
                      handleCellChange(selectedCell, fn.example);
                      setShowFormulaLibrary(false);
                      onNotify(`Формула ${fn.name} вставлена в ячейку ${selectedCell}.`);
                    }}
                    className="rounded border border-[#107C41] bg-[#ECFDF5] px-2.5 py-1 text-[11px] font-semibold text-[#107C41] hover:bg-[#D1FAE5] shrink-0"
                  >
                    Вставить в {selectedCell}
                  </button>
                </div>
              ))}
            </div>
          </div>
        </div>
      )}

      {/* Interactive Pivot Table Builder Modal */}
      {showPivotModal && (
        <div
          role="dialog"
          aria-modal="true"
          aria-label="Сводная таблица OmniExcel"
          onClick={(e) => {
            if (e.target === e.currentTarget) setShowPivotModal(false);
          }}
          onKeyDown={(e) => {
            if (e.key === 'Escape') setShowPivotModal(false);
          }}
          className="fixed inset-0 z-50 flex items-center justify-center bg-black/45 p-4"
        >
          <div className="flex max-h-[85vh] w-full max-w-2xl flex-col overflow-hidden rounded-lg border border-[#CBD5E1] bg-white text-[#1E2430] shadow-2xl">
            <div className="flex items-center justify-between border-b border-[#E2E8F0] bg-[#ECFDF5] px-4 py-3">
              <div className="flex items-center gap-2">
                <Table2 className="h-4 w-4 text-[#107C41]" />
                <h2 className="text-sm font-bold text-[#107C41]">
                  Конструктор сводной таблицы · {activeSheet.name}
                </h2>
              </div>
              <button
                type="button"
                onClick={() => setShowPivotModal(false)}
                aria-label="Закрыть сводную таблицу"
                className="rounded p-1 hover:bg-white"
              >
                <X className="h-4 w-4" />
              </button>
            </div>
            <div className="grid grid-cols-1 gap-3 border-b border-[#E2E8F0] bg-[#F8FAFC] p-4 sm:grid-cols-3 text-xs">
              <label className="space-y-1">
                <span className="font-semibold text-[#475569]">Строки (Группировка)</span>
                <select
                  value={pivotGroupCol}
                  onChange={(e) => setPivotGroupCol(Number(e.target.value))}
                  className="w-full rounded border border-[#CBD5E1] bg-white px-2 py-1.5 text-xs"
                >
                  {sheetHeaders.map((h) => (
                    <option key={h.col} value={h.col}>
                      {colIndexToLetter(h.col)} — {h.label}
                    </option>
                  ))}
                </select>
              </label>
              <label className="space-y-1">
                <span className="font-semibold text-[#475569]">Значения</span>
                <select
                  value={pivotValueCol}
                  onChange={(e) => setPivotValueCol(Number(e.target.value))}
                  className="w-full rounded border border-[#CBD5E1] bg-white px-2 py-1.5 text-xs"
                >
                  {sheetHeaders.map((h) => (
                    <option key={h.col} value={h.col}>
                      {colIndexToLetter(h.col)} — {h.label}
                    </option>
                  ))}
                </select>
              </label>
              <label className="space-y-1">
                <span className="font-semibold text-[#475569]">Агрегация</span>
                <select
                  value={pivotAgg}
                  onChange={(e) => setPivotAgg(e.target.value as typeof pivotAgg)}
                  className="w-full rounded border border-[#CBD5E1] bg-white px-2 py-1.5 text-xs"
                >
                  <option value="SUM">Сумма (SUM)</option>
                  <option value="AVERAGE">Среднее (AVERAGE)</option>
                  <option value="COUNT">Количество (COUNT)</option>
                  <option value="MIN">Минимум (MIN)</option>
                  <option value="MAX">Максимум (MAX)</option>
                </select>
              </label>
            </div>
            <div className="flex-1 overflow-y-auto p-4">
              {pivotSummary.items.length === 0 ? (
                <p className="text-xs text-[#64748B]">Нет данных для группировки в выбранных столбцах.</p>
              ) : (
                <table className="w-full border-collapse text-xs tabular-nums">
                  <thead>
                    <tr className="border-b border-[#CBD5E1] bg-[#F1F5F9] text-left">
                      <th className="px-3 py-2 font-semibold">{sheetHeaders[pivotGroupCol]?.label}</th>
                      <th className="px-3 py-2 text-right font-semibold">Строк</th>
                      <th className="px-3 py-2 text-right font-semibold">
                        {pivotAgg} ({sheetHeaders[pivotValueCol]?.label})
                      </th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-[#EEF1F5]">
                    {pivotSummary.items.map((row) => (
                      <tr key={row.group} className="hover:bg-[#F8FAFC]">
                        <td className="px-3 py-2 font-medium">{row.group}</td>
                        <td className="px-3 py-2 text-right text-[#64748B]">{row.count}</td>
                        <td className="px-3 py-2 text-right font-mono font-semibold text-[#107C41]">
                          {row.value.toLocaleString('ru-RU')}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                  <tfoot>
                    <tr className="border-t-2 border-[#CBD5E1] bg-[#ECFDF5] font-bold">
                      <td className="px-3 py-2">Общий итог</td>
                      <td className="px-3 py-2 text-right">
                        {pivotSummary.items.reduce((a, b) => a + b.count, 0)}
                      </td>
                      <td className="px-3 py-2 text-right font-mono text-[#107C41]">
                        {pivotSummary.grandTotal.toLocaleString('ru-RU')}
                      </td>
                    </tr>
                  </tfoot>
                </table>
              )}
            </div>
            <div className="flex items-center justify-end gap-2 border-t border-[#E2E8F0] bg-[#F8FAFC] px-4 py-3 text-xs">
              <button
                type="button"
                onClick={() => setShowPivotModal(false)}
                className="rounded border border-[#CBD5E1] bg-white px-3 py-1.5 font-medium text-[#334155] hover:bg-[#F1F5F9]"
              >
                Закрыть
              </button>
              <button
                type="button"
                onClick={handleInsertPivotSheet}
                disabled={pivotSummary.items.length === 0}
                className="rounded bg-[#107C41] px-3 py-1.5 font-semibold text-white hover:bg-[#0D6534] disabled:opacity-40"
              >
                Создать лист со сводной
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Goal Seek (What-If Analysis) Modal */}
      {showGoalSeekModal && (
        <div
          role="dialog"
          aria-modal="true"
          aria-label="Подбор параметра (Goal Seek)"
          onClick={(e) => {
            if (e.target === e.currentTarget) setShowGoalSeekModal(false);
          }}
          onKeyDown={(e) => {
            if (e.key === 'Escape') setShowGoalSeekModal(false);
          }}
          className="fixed inset-0 z-50 flex items-center justify-center bg-black/45 p-4"
        >
          <div className="w-full max-w-md overflow-hidden rounded-lg border border-[#CBD5E1] bg-white text-[#1E2430] shadow-2xl">
            <div className="flex items-center justify-between border-b border-[#E2E8F0] bg-[#ECFDF5] px-4 py-3">
              <div className="flex items-center gap-2">
                <Crosshair className="h-4 w-4 text-[#107C41]" />
                <h2 className="text-sm font-bold text-[#107C41]">Подбор параметра (Goal Seek)</h2>
              </div>
              <button
                type="button"
                onClick={() => setShowGoalSeekModal(false)}
                aria-label="Закрыть подбор параметра"
                className="rounded p-1 hover:bg-white"
              >
                <X className="h-4 w-4" />
              </button>
            </div>
            <div className="space-y-3 p-4 text-xs">
              <p className="text-[#475569]">
                Находит точное значение изменяемой ячейки, чтобы формула в целевой ячейке достигла нужного результата.
              </p>
              <div className="grid grid-cols-3 gap-2">
                <label className="space-y-1">
                  <span className="font-semibold text-[#334155]">Целевая ячейка</span>
                  <input
                    type="text"
                    value={goalTargetCell}
                    onChange={(e) => setGoalTargetCell(e.target.value.toUpperCase())}
                    className="w-full rounded border border-[#CBD5E1] px-2 py-1.5 font-mono text-xs"
                  />
                </label>
                <label className="space-y-1">
                  <span className="font-semibold text-[#334155]">Целевое знач.</span>
                  <input
                    type="number"
                    value={goalTargetVal}
                    onChange={(e) => setGoalTargetVal(e.target.value)}
                    className="w-full rounded border border-[#CBD5E1] px-2 py-1.5 font-mono text-xs"
                  />
                </label>
                <label className="space-y-1">
                  <span className="font-semibold text-[#334155]">Изменяя ячейку</span>
                  <input
                    type="text"
                    value={goalChangingCell}
                    onChange={(e) => setGoalChangingCell(e.target.value.toUpperCase())}
                    className="w-full rounded border border-[#CBD5E1] px-2 py-1.5 font-mono text-xs"
                  />
                </label>
              </div>
              <button
                type="button"
                onClick={() => {
                  const targetNum = Number(goalTargetVal.replace(',', '.'));
                  if (!Number.isFinite(targetNum)) return;
                  const res = solveGoalSeek(grid, goalTargetCell, targetNum, goalChangingCell, namedRanges);
                  setGoalResult(res);
                }}
                className="w-full rounded bg-[#107C41] px-3 py-2 font-semibold text-white hover:bg-[#0D6534]"
              >
                Найти решение
              </button>
              {goalResult && (
                <div className="rounded border border-[#CBD5E1] bg-[#F8FAFC] p-3 space-y-1">
                  <div className="font-semibold text-[#1E2430]">
                    {goalResult.converged ? 'Решение найдено' : 'Приближённое решение'} (итераций: {goalResult.iterations})
                  </div>
                  <div className="font-mono text-[#107C41]">
                    {goalChangingCell} = <strong>{goalResult.solutionValue}</strong> → {goalTargetCell} ≈{' '}
                    <strong>{goalResult.achievedTarget}</strong>
                  </div>
                  <button
                    type="button"
                    onClick={() => {
                      handleCellChange(goalChangingCell, String(goalResult.solutionValue));
                      setShowGoalSeekModal(false);
                      onNotify(`Подбор параметра применён: ${goalChangingCell} = ${goalResult.solutionValue}.`);
                    }}
                    className="mt-2 rounded border border-[#107C41] bg-[#ECFDF5] px-3 py-1 font-semibold text-[#107C41] hover:bg-[#D1FAE5]"
                  >
                    Применить значение в таблицу
                  </button>
                </div>
              )}
            </div>
          </div>
        </div>
      )}
      {/* Analysis ToolPak (simple-statistics) Modal */}
      {showStatsModal && (
        <div
          role="dialog"
          aria-modal="true"
          aria-label="Пакет анализа данных (Analysis ToolPak)"
          onClick={(e) => {
            if (e.target === e.currentTarget) setShowStatsModal(false);
          }}
          onKeyDown={(e) => {
            if (e.key === 'Escape') setShowStatsModal(false);
          }}
          className="fixed inset-0 z-50 flex items-center justify-center bg-black/45 p-4"
        >
          <div className="w-full max-w-2xl overflow-hidden rounded-lg border border-[#CBD5E1] bg-white text-[#1E2430] shadow-2xl">
            <div className="flex items-center justify-between border-b border-[#E2E8F0] bg-[#ECFDF5] px-4 py-3">
              <div className="flex items-center gap-2">
                <TrendingUp className="h-4 w-4 text-[#107C41]" />
                <div>
                  <h2 className="text-sm font-bold text-[#107C41]">
                    Пакет анализа данных (Analysis ToolPak · simple-statistics)
                  </h2>
                  <p className="text-[11px] text-[#475569]">
                    Описательная статистика, квартили, выбросы Z-score и линейная регрессия (R²)
                  </p>
                </div>
              </div>
              <button
                type="button"
                onClick={() => setShowStatsModal(false)}
                aria-label="Закрыть пакет анализа"
                className="rounded p-1 hover:bg-white"
              >
                <X className="h-4 w-4" />
              </button>
            </div>

            <div className="max-h-[75vh] space-y-4 overflow-y-auto p-4 text-xs">
              <div className="flex flex-wrap items-end gap-3 rounded border border-[#E2E8F0] bg-[#F8FAFC] p-3">
                <label className="space-y-1">
                  <span className="block font-semibold text-[#334155]">Столбец X (основной)</span>
                  <select
                    value={statsColX}
                    onChange={(e) => setStatsColX(Number(e.target.value))}
                    className="rounded border border-[#CBD5E1] bg-white px-2 py-1.5 text-xs"
                  >
                    {Array.from({ length: Math.min(cols, 12) }, (_, cIdx) => {
                      const colL = colIndexToLetter(cIdx);
                      const headerText = grid[`${colL}1`] || `Столбец ${colL}`;
                      return (
                        <option key={colL} value={cIdx}>
                          {colL}: {headerText}
                        </option>
                      );
                    })}
                  </select>
                </label>

                <label className="space-y-1">
                  <span className="block font-semibold text-[#334155]">Столбец Y (для регрессии)</span>
                  <select
                    value={statsColY}
                    onChange={(e) => setStatsColY(Number(e.target.value))}
                    className="rounded border border-[#CBD5E1] bg-white px-2 py-1.5 text-xs"
                  >
                    {Array.from({ length: Math.min(cols, 12) }, (_, cIdx) => {
                      const colL = colIndexToLetter(cIdx);
                      const headerText = grid[`${colL}1`] || `Столбец ${colL}`;
                      return (
                        <option key={colL} value={cIdx}>
                          {colL}: {headerText}
                        </option>
                      );
                    })}
                  </select>
                </label>

                <label className="inline-flex cursor-pointer items-center gap-1.5 pb-1.5 text-[11px] font-medium text-[#334155]">
                  <input
                    type="checkbox"
                    checked={statsExcludeTotals}
                    onChange={(e) => setStatsExcludeTotals(e.target.checked)}
                    className="rounded border-[#CBD5E1]"
                  />
                  <span>Исключить строки «Итого»</span>
                </label>
              </div>

              {analysisToolPak.statsX.count === 0 ? (
                <div className="rounded border border-amber-200 bg-amber-50 p-3 text-amber-800">
                  В выбранном столбце {colIndexToLetter(statsColX)} не найдено числовых данных для анализа. Выберите столбец с числами (например, C или D).
                </div>
              ) : (
                <>
                  <div>
                    <h3 className="mb-2 text-xs font-bold uppercase tracking-wider text-[#475569]">
                      Описательная статистика — столбец {colIndexToLetter(statsColX)} (
                      {grid[`${colIndexToLetter(statsColX)}1`] || colIndexToLetter(statsColX)})
                    </h3>
                    <div className="grid grid-cols-2 gap-2 sm:grid-cols-4">
                      {[
                        ['Количество (N)', String(analysisToolPak.statsX.count)],
                        ['Сумма', analysisToolPak.statsX.sum.toLocaleString('ru-RU')],
                        ['Среднее (Mean)', analysisToolPak.statsX.mean.toLocaleString('ru-RU')],
                        ['Медиана', analysisToolPak.statsX.median.toLocaleString('ru-RU')],
                        ['Минимум', analysisToolPak.statsX.min.toLocaleString('ru-RU')],
                        ['Максимум', analysisToolPak.statsX.max.toLocaleString('ru-RU')],
                        ['Размах (Range)', analysisToolPak.statsX.range.toLocaleString('ru-RU')],
                        ['Ст. отклонение (σ)', analysisToolPak.statsX.stdDev.toLocaleString('ru-RU')],
                        ['Дисперсия (s²)', analysisToolPak.statsX.variance.toLocaleString('ru-RU')],
                        ['Квартиль Q1 (25%)', analysisToolPak.statsX.q1.toLocaleString('ru-RU')],
                        ['Квартиль Q3 (75%)', analysisToolPak.statsX.q3.toLocaleString('ru-RU')],
                        ['IQR (Q3 − Q1)', analysisToolPak.statsX.iqr.toLocaleString('ru-RU')],
                      ].map(([label, val]) => (
                        <div key={label} className="rounded border border-[#E2E8F0] bg-white px-2.5 py-2">
                          <div className="text-[10px] text-[#64748B]">{label}</div>
                          <div className="mt-0.5 font-mono text-xs font-bold text-[#1E2430]">{val}</div>
                        </div>
                      ))}
                    </div>

                    <div className="mt-2 flex flex-wrap items-center gap-3 text-[11px] text-[#475569]">
                      <span>
                        Асимметрия (Skewness):{' '}
                        <strong className="font-mono text-[#1E2430]">
                          {analysisToolPak.statsX.skewness !== null ? analysisToolPak.statsX.skewness : 'н/д'}
                        </strong>
                      </span>
                      <span>
                        Выбросы (|Z| ≥ 1.5):{' '}
                        <strong className="font-mono text-[#1E2430]">
                          {analysisToolPak.statsX.outliers.length === 0
                            ? 'не обнаружены'
                            : analysisToolPak.statsX.outliers
                                .map((o) => `${o.value.toLocaleString('ru-RU')} (z=${o.zScore})`)
                                .join(', ')}
                        </strong>
                      </span>
                    </div>
                  </div>

                  {analysisToolPak.regression && (
                    <div className="rounded border border-[#107C41]/30 bg-[#ECFDF5]/60 p-3">
                      <h3 className="mb-1.5 text-xs font-bold text-[#107C41]">
                        Линейная регрессия и корреляция ({colIndexToLetter(statsColX)} →{' '}
                        {colIndexToLetter(statsColY)})
                      </h3>
                      <div className="grid grid-cols-1 gap-2 sm:grid-cols-2">
                        <div className="rounded bg-white px-2.5 py-2 border border-[#D1FAE5]">
                          <div className="text-[10px] text-[#64748B]">Уравнение тренда</div>
                          <div className="font-mono text-xs font-bold text-[#107C41]">
                            {analysisToolPak.regression.equationText}
                          </div>
                        </div>
                        <div className="rounded bg-white px-2.5 py-2 border border-[#D1FAE5]">
                          <div className="text-[10px] text-[#64748B]">Достоверность аппроксимации (R²)</div>
                          <div className="font-mono text-xs font-bold text-[#1E2430]">
                            R² = {analysisToolPak.regression.rSquared} · Корреляция r ={' '}
                            {analysisToolPak.regression.correlation}
                          </div>
                        </div>
                      </div>
                      <div className="mt-2 text-[11px] text-[#334155]">
                        Прогноз следующего значения Y:{' '}
                        <strong className="font-mono text-[#107C41]">
                          {analysisToolPak.regression.predictNext.toLocaleString('ru-RU')}
                        </strong>
                      </div>
                    </div>
                  )}
                </>
              )}

              <div className="flex flex-wrap items-center justify-end gap-2 border-t border-[#E2E8F0] pt-3">
                {onAskAiAboutCell && analysisToolPak.statsX.count > 0 && (
                  <button
                    type="button"
                    onClick={() => {
                      const st = analysisToolPak.statsX;
                      const reg = analysisToolPak.regression;
                      const colXName = grid[`${colIndexToLetter(statsColX)}1`] || colIndexToLetter(statsColX);
                      const colYName = grid[`${colIndexToLetter(statsColY)}1`] || colIndexToLetter(statsColY);
                      const summaryPrompt = `Проанализируй статистику столбца «${colXName}»: N=${st.count}, Сумма=${st.sum}, Среднее=${st.mean}, Медиана=${st.median}, Мин=${st.min}, Макс=${st.max}, Ст.отклонение=${st.stdDev}, Q1=${st.q1}, Q3=${st.q3}, Выбросы=${st.outliers.length}.${
                        reg
                          ? ` Линейная регрессия ${colXName} → ${colYName}: ${reg.equationText}, R²=${reg.rSquared}, r=${reg.correlation}, прогноз=${reg.predictNext}.`
                          : ''
                      } Дай краткие бизнес-выводы и рекомендации.`;
                      onAskAiAboutCell(summaryPrompt);
                      setShowStatsModal(false);
                    }}
                    className="inline-flex items-center gap-1.5 rounded border border-[#185ABD]/40 bg-[#EFF6FF] px-3 py-1.5 font-semibold text-[#185ABD] hover:bg-[#DBEAFE]"
                  >
                    <Sparkles className="h-3.5 w-3.5" />
                    <span>Анализ ИИ</span>
                  </button>
                )}
                <button
                  type="button"
                  disabled={analysisToolPak.statsX.count === 0}
                  onClick={() => {
                    const st = analysisToolPak.statsX;
                    const reg = analysisToolPak.regression;
                    const colXL = colIndexToLetter(statsColX);
                    const colYL = colIndexToLetter(statsColY);
                    const reportGrid: CellGrid = {
                      A1: 'Показатель (Analysis ToolPak)',
                      B1: `Значение (${grid[`${colXL}1`] || colXL})`,
                      A2: 'Количество (N)',
                      B2: String(st.count),
                      A3: 'Сумма',
                      B3: String(st.sum),
                      A4: 'Среднее арифметическое',
                      B4: String(st.mean),
                      A5: 'Медиана',
                      B5: String(st.median),
                      A6: 'Минимум',
                      B6: String(st.min),
                      A7: 'Максимум',
                      B7: String(st.max),
                      A8: 'Размах (Max − Min)',
                      B8: String(st.range),
                      A9: 'Стандартное отклонение (σ)',
                      B9: String(st.stdDev),
                      A10: 'Дисперсия (s²)',
                      B10: String(st.variance),
                      A11: 'Квартиль Q1 (25%)',
                      B11: String(st.q1),
                      A12: 'Квартиль Q3 (75%)',
                      B12: String(st.q3),
                      A13: 'Межквартильный размах (IQR)',
                      B13: String(st.iqr),
                      A14: 'Асимметрия (Skewness)',
                      B14: st.skewness !== null ? String(st.skewness) : 'н/д',
                      A15: 'Выбросов (|Z| ≥ 1.5)',
                      B15: String(st.outliers.length),
                    };
                    if (reg) {
                      reportGrid.A17 = `Линейная регрессия (${colXL} → ${colYL})`;
                      reportGrid.B17 = reg.equationText;
                      reportGrid.A18 = 'Коэффициент детерминации (R²)';
                      reportGrid.B18 = String(reg.rSquared);
                      reportGrid.A19 = 'Корреляция Пирсона (r)';
                      reportGrid.B19 = String(reg.correlation);
                      reportGrid.A20 = 'Прогноз следующего Y';
                      reportGrid.B20 = String(reg.predictNext);
                    }
                    const newSheetId = `stats-${Date.now()}`;
                    setSheets((prev) => [
                      ...prev,
                      { id: newSheetId, name: 'Статистика', grid: reportGrid },
                    ]);
                    setActiveSheetId(newSheetId);
                    setShowStatsModal(false);
                    onNotify('Отчёт «Пакет анализа (Статистика)» выгружен на новый лист.');
                  }}
                  className="inline-flex items-center gap-1.5 rounded bg-[#107C41] px-3 py-1.5 font-semibold text-white hover:bg-[#0D6534] disabled:opacity-50"
                >
                  <Table2 className="h-3.5 w-3.5" />
                  <span>Выгрузить отчёт на новый лист</span>
                </button>
              </div>
            </div>
          </div>
        </div>
      )}
      {/* Apache ECharts Enterprise BI Dashboard Modal */}
      <ExcelEChartsBiModal
        open={showBiModal}
        sheetName={activeSheet.name}
        points={proChartPoints}
        onClose={() => setShowBiModal(false)}
        onSendToSlides={onSendChartImageToSlides}
        onNotify={onNotify}
      />

      {/* AlaSQL Power Query SQL Analytics Modal */}
      {showSqlModal && (() => {
        const headers: string[] = [];
        for (let c = 0; c < cols; c += 1) {
          headers.push(
            evaluateCellValue(`${colIndexToLetter(c)}1`, grid, new Set(), namedRanges) ||
              colIndexToLetter(c)
          );
        }
        const sqlRecords = collectActiveSheetRecords();
        return (
          <ExcelSqlQueryModal
            open={showSqlModal}
            sheetName={activeSheet.name}
            headers={headers}
            records={sqlRecords}
            onClose={() => setShowSqlModal(false)}
            onCreateSheetFromResult={(newName, newGrid) => {
              const newId = `sql-${Date.now()}`;
              setSheets((prev) => [...prev, { id: newId, name: newName, grid: newGrid }]);
              setActiveSheetId(newId);
            }}
            onNotify={onNotify}
          />
        );
      })()}

      {showPivotBuilderModal && (() => {
        const headers: string[] = [];
        for (let c = 0; c < cols; c += 1) {
          headers.push(
            evaluateCellValue(`${colIndexToLetter(c)}1`, grid, new Set(), namedRanges) ||
              colIndexToLetter(c)
          );
        }
        return (
          <ExcelPivotModal
            open={showPivotBuilderModal}
            sheetName={activeSheet.name}
            headers={headers}
            records={collectActiveSheetRecords()}
            onClose={() => setShowPivotBuilderModal(false)}
            onCreateSheetFromPivot={(newName, newGrid) => {
              const newId = `piv-${Date.now()}`;
              setSheets((prev) => [...prev, { id: newId, name: newName, grid: newGrid }]);
              setActiveSheetId(newId);
            }}
            onNotify={onNotify}
          />
        );
      })()}

      <ExcelVirtual100kModal
        open={showVirtual100kModal}
        onClose={() => setShowVirtual100kModal(false)}
        onNotify={onNotify}
      />

      {/* Math.js Scientific CAS & Matrix Solver Modal */}
      {showCasModal && (() => {
        const casRes = solveMathCasExpression(casExpr, casMode, casVar);
        return (
          <div
            role="dialog"
            aria-modal="true"
            aria-label="Научный CAS и Матрицы (Math.js)"
            onClick={(e) => {
              if (e.target === e.currentTarget) setShowCasModal(false);
            }}
            onKeyDown={(e) => {
              if (e.key === 'Escape') setShowCasModal(false);
            }}
            className="fixed inset-0 z-50 flex items-center justify-center bg-black/45 p-4"
          >
            <div className="w-full max-w-xl overflow-hidden rounded-lg border border-[#CBD5E1] bg-white text-[#1E2430] shadow-2xl">
              <div className="flex items-center justify-between border-b border-[#E2E8F0] bg-[#EFF6FF] px-4 py-3">
                <div className="flex items-center gap-2">
                  <Calculator className="h-4 w-4 text-[#185ABD]" />
                  <div>
                    <h2 className="text-sm font-bold text-[#185ABD]">
                      Научный CAS и Матрицы (Math.js + KaTeX)
                    </h2>
                    <p className="text-[11px] text-[#475569]">
                      Символьные производные, упрощение алгебры, матрицы, системы Ax=b и конвертация единиц
                    </p>
                  </div>
                </div>
                <button
                  type="button"
                  onClick={() => setShowCasModal(false)}
                  aria-label="Закрыть CAS калькулятор"
                  className="rounded p-1 hover:bg-white"
                >
                  <X className="h-4 w-4" />
                </button>
              </div>

              <div className="space-y-3 p-4 text-xs">
                <div className="flex flex-wrap gap-1.5">
                  {MATH_CAS_PRESETS.map((preset) => (
                    <button
                      key={preset.id}
                      type="button"
                      onClick={() => {
                        setCasMode(preset.mode);
                        setCasExpr(preset.expression);
                        if (preset.variable) setCasVar(preset.variable);
                      }}
                      className="rounded border border-[#CBD5E1] bg-[#F8FAFC] px-2 py-1 text-[11px] font-medium text-[#334155] hover:border-[#185ABD] hover:bg-[#EFF6FF]"
                    >
                      {preset.label}
                    </button>
                  ))}
                </div>

                <div className="flex flex-wrap items-center gap-2">
                  <select
                    value={casMode}
                    onChange={(e) => setCasMode(e.target.value as MathCasMode)}
                    aria-label="Режим вычисления CAS"
                    className="rounded border border-[#CBD5E1] bg-white px-2 py-1.5 text-xs font-medium"
                  >
                    <option value="evaluate">Вычислить (Матрицы / Единицы / Числа)</option>
                    <option value="simplify">Упростить алгебру (Simplify)</option>
                    <option value="derivative">Производная d/dx (Derivative)</option>
                  </select>
                  {casMode === 'derivative' && (
                    <label className="inline-flex items-center gap-1 text-[11px] text-[#475569]">
                      <span>по</span>
                      <input
                        type="text"
                        value={casVar}
                        onChange={(e) => setCasVar(e.target.value)}
                        className="w-10 rounded border border-[#CBD5E1] px-1.5 py-1 font-mono text-xs text-center"
                      />
                    </label>
                  )}
                </div>

                <input
                  type="text"
                  value={casExpr}
                  onChange={(e) => setCasExpr(e.target.value)}
                  placeholder="Например: det([[4, 2], [1, 3]]) или 120 km/h to m/s"
                  aria-label="Математическое выражение Math.js"
                  className="w-full rounded border border-[#CBD5E1] bg-[#F8FAFC] px-3 py-2 font-mono text-xs text-[#1E2430] focus:border-[#185ABD] focus:bg-white focus:outline-none"
                />

                {casRes.ok ? (
                  <div className="space-y-2 rounded border border-[#BFDBFE] bg-[#F8FAFC] p-3">
                    <div className="text-[10px] font-semibold uppercase tracking-wider text-[#64748B]">
                      Результат (Math.js)
                    </div>
                    <div className="font-mono text-sm font-bold text-[#107C41] break-all">
                      {casRes.resultText}
                    </div>
                    {casRes.latex && (
                      <div className="overflow-x-auto rounded border border-[#E2E8F0] bg-white px-3 py-2">
                        <KatexFormula latex={casRes.latex} displayMode />
                      </div>
                    )}
                  </div>
                ) : (
                  <div className="rounded border border-amber-200 bg-amber-50 p-2.5 text-amber-800">
                    {casRes.error}
                  </div>
                )}

                <div className="flex items-center justify-end gap-2 border-t border-[#E2E8F0] pt-3">
                  <button
                    type="button"
                    disabled={!casRes.ok}
                    onClick={() => {
                      handleCellChange(selectedCell, casRes.resultText);
                      setShowCasModal(false);
                      onNotify(`Результат CAS (${casRes.resultText}) вставлен в ячейку ${selectedCell}.`);
                    }}
                    className="rounded bg-[#107C41] px-3 py-1.5 font-semibold text-white hover:bg-[#0D6534] disabled:opacity-50"
                  >
                    Вставить в ячейку {selectedCell}
                  </button>
                </div>
              </div>
            </div>
          </div>
        );
      })()}
    </div>
  );
}
