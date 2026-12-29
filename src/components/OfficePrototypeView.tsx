import { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlignCenter,
  AlignLeft,
  AlignRight,
  ArrowDown,
  ArrowUp,
  BarChart3,
  Bold,
  BookOpen,
  Check,
  ChevronLeft,
  ChevronRight,
  CloudUpload,
  Columns2,
  Copy,
  Download,
  Eraser,
  Eye,
  FileCode2,
  FilePlus2,
  FileSpreadsheet,
  FileText,
  Filter,
  FolderArchive,
  GitCompare,
  Grid,
  History,
  Italic,
  Keyboard,
  Link2,
  ListTree,
  Maximize2,
  MessageSquare,
  Minus,
  Monitor,
  Pause,
  Pencil,
  Play,
  Plus,
  Presentation,
  Printer,
  Redo2,
  RotateCcw,
  Save,
  Search,
  Server,
  Smartphone,
  Sparkles,
  Strikethrough,
  Table as TableIcon,
  Terminal,
  Trash2,
  Underline,
  Undo2,
  Upload,
  Waypoints,
  X,
} from 'lucide-react';
import { extractDocxText } from '../services/googleDrive';
import {
  clearPersistedOfficeWorkspace,
  loadPersistedOfficeWorkspace,
  savePersistedOfficeWorkspace,
  WebDavSyncAdapter,
  type ReviewCommentItem,
  type WebDavConfig,
} from '../services/storageAdapter';
import type { OfficeAppMode } from '../types/office';
import { buildDocxBlob } from '../utils/docxExporter';
import {
  colIndexToLetter,
  evaluateCellValue,
  gridToCsv,
  parseCellRef,
  type CellGrid,
} from '../utils/formulaEngine';
import { BUILTIN_MACROS, runExcelMacro, runWordMacro } from '../utils/macroEngine';
import {
  buildPptxBlob,
  buildXlsxBlob,
  parseCsvToGrid,
  parsePptxBuffer,
  parseXlsxBuffer,
  type ExcelSheetData,
  type SlideDocumentItem,
} from '../utils/openXmlCodecs';
import {
  computeLineDiff,
  summarizeDiff,
  type LocalVersionSnapshot,
} from '../utils/versionDiff';
import {
  buildSlidesHtmlHandout,
  buildWordTocMarkdown,
  computeWordReadability,
  extractWordHeadings,
} from '../utils/wordAnalytics';
import {
  OFFICE_TEMPLATES,
  resolveLiveWordFormulas,
  type OfficeDocumentTemplate,
} from '../utils/wordFormulaBridge';
import { ExcelLiveChartCard, type ExcelChartType } from './ExcelLiveChartCard';
import { KeyboardShortcutsModal } from './KeyboardShortcutsModal';

export type SlideItem = SlideDocumentItem;

export interface OfficeSuiteExportData {
  wordTitle: string;
  wordContent: string;
  excelTitle: string;
  excelCsv: string;
  excelSheets: ExcelSheetData[];
  slidesTitle: string;
  slides: SlideDocumentItem[];
  slidesJson: string;
}

export interface IncomingOfficeDocument {
  id: string;
  targetMode: 'word' | 'excel' | 'powerpoint';
  title: string;
  wordText?: string;
  excelSheets?: ExcelSheetData[];
  slides?: SlideDocumentItem[];
}

interface OfficePrototypeViewProps {
  onSaveAllToOmniOfficeDrive: () => void;
  onDownloadOmniOfficeZip: () => void;
  onOpenCommandPalette: () => void;
  onSyncExportData: (data: OfficeSuiteExportData) => void;
  onNotify: (msg: string) => void;
  hasDriveToken: boolean;
  incomingDocument?: IncomingOfficeDocument | null;
  onConsumeIncomingDocument?: () => void;
  nativeShellMode?: boolean;
  externalMode?: OfficeAppMode;
  onModeChange?: (mode: OfficeAppMode) => void;
}

type RibbonSubTab =
  | 'Файл'
  | 'Главная'
  | 'Вставка'
  | 'Контекст'
  | 'Рецензирование'
  | 'Вид'
  | 'Омникор';

const DEFAULT_EXCEL_COLS = 5;
const DEFAULT_EXCEL_ROWS = 10;

const INITIAL_WORD = `# План интеграции OmniOffice в Омникор (Windows + Android)

## 1. Архитектура без зависимости от Google
1. Единая кодовая база: TypeScript + React + MS Fluent Ribbon, сборка под Windows (Tauri v2 / .exe) и Android (Tauri v2 Mobile / APK / Touch PWA) без зависимости от Google Play Services.
2. Локально-первое хранение (Local-First): все правки автоматически сохраняются на устройстве, экспорт и импорт работают с открытыми форматами .docx, .xlsx, .pptx, .csv и .md.

## 2. Синхронизация и автоматизация
3. Синхронизация по выбору: WebDAV / Nextcloud / Syncthing, локальный пакет OmniOffice_Package.zip, перенос сессии .omnioffice.json или опциональная папка Google Диск / OmniOffice.
4. Совместная работа и макросы: мгновенный обмен правками между вкладками, рецензирование с комментариями, Track Changes, 8 встроенных макросов и Time-Travel Diff.`;

const INITIAL_EXCEL_GRID: CellGrid = {
  A1: 'Модуль OmniOffice',
  B1: 'Донор GitHub',
  C1: 'Дни',
  D1: 'Платформы',
  E1: 'Статус',
  A2: 'MS Fluent Ribbon оболочка',
  B2: 'microsoft/fluentui',
  C2: '5',
  D2: 'Win + Android',
  E2: 'Готово',
  A3: 'Текстовый движок (.docx)',
  B3: 'Harbour-Enterprises/superdoc',
  C3: '6',
  D3: 'Win + Android',
  E3: 'Готово',
  A4: 'Таблицы и формулы (.xlsx)',
  B4: 'dream-num/univer',
  C4: '7',
  D4: 'Win + Android',
  E4: 'Готово',
  A5: 'Презентации (.pptx)',
  B5: 'pipipi-pikachu/PPTist',
  C5: '5',
  D5: 'Win + Android',
  E5: 'Готово',
  A6: 'Local-First + WebDAV / CRDT',
  B6: 'yjs/yjs + Tauri v2',
  C6: '6',
  D6: 'Win + Android',
  E6: 'Готово',
  A7: 'ИТОГО (дней)',
  B7: '=COUNT(C2:C6)',
  C7: '=SUM(C2:C6)',
  D7: '=AVERAGE(C2:C6)',
  E7: '=IF(C7>25, "Полный цикл", "Быстрый старт")',
};

const INITIAL_SHEETS: ExcelSheetData[] = [
  { id: 'sheet-plan', name: 'План сборки', grid: INITIAL_EXCEL_GRID },
  {
    id: 'sheet-budget',
    name: 'Ресурсы (Win/Android)',
    grid: {
      A1: 'Компонент',
      B1: 'Платформа',
      C1: 'Размер (МБ)',
      D1: 'Зависимость GMS',
      E1: 'Примечание',
      A2: 'Ядро Tauri v2 + UI',
      B2: 'Windows',
      C2: '14',
      D2: 'Нет',
      E2: 'WebView2 встроен в Windows 10/11',
      A3: 'Мобильная сборка APK',
      B3: 'Android',
      C3: '18',
      D3: 'Нет',
      E3: 'Работает на AOSP / Huawei / GrapheneOS',
      A4: 'Движки Word+Excel+PPT',
      B4: 'Общие',
      C4: '4',
      D4: 'Нет',
      E4: 'OpenXML кодеки .docx/.xlsx/.pptx',
      A5: 'Итого дистрибутив',
      B5: '=COUNT(C2:C4)',
      C5: '=SUM(C2:C4)',
      D5: '0% Google',
      E5: '=IF(C5<50, "Компактно", "Оптимизировать")',
    },
  },
];

const INITIAL_SLIDES: SlideDocumentItem[] = [
  {
    id: 'slide-1',
    title: 'OmniOffice: Единый MS Office внутри Омникора',
    subtitle: 'Windows Desktop + Android Mobile · Local-First без зависимости от Google',
    body: '• Один привычный интерфейс Fluent Ribbon (7 рабочих вкладок без заглушек)\n• Полная оффлайн-работа с открытыми форматами .docx, .xlsx, .pptx, .csv\n• Синхронизация через WebDAV / Nextcloud / .omnioffice.json или Google Диск',
    notes: 'Подчеркнуть, что Google Play Services и Google Диск не требуются для повседневной работы.',
    layout: 'bullets',
  },
  {
    id: 'slide-2',
    title: 'Архитектура «Франкенштейна» из GitHub-доноров',
    subtitle: 'Личное приложение — объединяем сильнейшие open-source движки',
    body: '• Word: OpenXML .docx, оглавление, Outline, Track Changes и живые формулы {{Excel!C7}}\n• Excel: 16+ формул (=SUM, =MEDIAN, =COUNTIF, =SUMIF, =ROUND), 3 типа SVG-диаграмм, A–L столбцы\n• PowerPoint: .pptx + HTML-раздатка, 4 макета слайдов, таймер и автопоказ докладчика\n• Упаковка: Tauri v2 (Windows .msi/.exe и Android .apk)',
    notes: 'Показать переключение типов диаграмм (Столбчатая / Линейная / Круговая) в Excel.',
    layout: 'two-col',
  },
  {
    id: 'slide-3',
    title: 'История версий, 8 макросов и рецензирование',
    subtitle: 'Контроль всех правок между Windows-ПК и Android-смартфоном',
    body: '• Локальные Time-Travel снапшоты с построчным Diff и мгновенным откатом\n• 8 встроенных макросов для автоматизации Word и Excel\n• Справочник горячих клавиш MS Office и сквозной поиск Ctrl+K',
    notes: 'Продемонстрировать вкладки «Рецензирование», «Вид» и «Омникор».',
    layout: 'metrics',
  },
];

const INITIAL_COMMENTS: ReviewCommentItem[] = [
  {
    id: 'cmt-1',
    docType: 'word',
    author: 'Архитектор Омникора',
    text: 'Проверить экспорт .docx/.xlsx/.pptx, 22 новые функции и выгрузку в папку Google Диск / OmniOffice.',
    createdAt: 'Сегодня',
    resolved: false,
  },
];

const MODULE_ACCENTS: Record<
  OfficeAppMode,
  { color: string; ribbonLabel: string; donorHint: string }
> = {
  word: {
    color: '#185ABD',
    ribbonLabel: 'Макет',
    donorHint: 'OmniWord · OpenXML .docx · Track Changes',
  },
  excel: {
    color: '#107C41',
    ribbonLabel: 'Формулы и Данные',
    donorHint: 'OmniExcel · 16+ формул · 3 вида диаграмм',
  },
  powerpoint: {
    color: '#C43E1C',
    ribbonLabel: 'Дизайн и Показ',
    donorHint: 'OmniSlides · OpenXML .pptx · Таймер докладчика',
  },
  omnicore: {
    color: '#464775',
    ribbonLabel: 'Платформы',
    donorHint: 'OmniCore Bridge · Windows + Android (без GMS)',
  },
};

const SNAPSHOTS_STORAGE_KEY = 'omnioffice_local_snapshots_v1';

function loadSnapshots(): LocalVersionSnapshot[] {
  try {
    const raw = localStorage.getItem(SNAPSHOTS_STORAGE_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed : [];
  } catch {
    return [];
  }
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

function formatExcelDisplayValue(
  computed: string,
  fmt: 'general' | 'rub' | 'percent'
): string {
  if (!computed || Number.isNaN(Number(computed))) return computed;
  const num = Number(computed);
  if (fmt === 'rub') return `${num.toLocaleString('ru-RU')} ₽`;
  if (fmt === 'percent') return `${num}%`;
  return computed;
}

function formatTimer(seconds: number): string {
  const mins = String(Math.floor(seconds / 60)).padStart(2, '0');
  const secs = String(seconds % 60).padStart(2, '0');
  return `${mins}:${secs}`;
}

export function OfficePrototypeView({
  onSaveAllToOmniOfficeDrive,
  onDownloadOmniOfficeZip,
  onOpenCommandPalette,
  onSyncExportData,
  onNotify,
  hasDriveToken,
  incomingDocument,
  onConsumeIncomingDocument,
  nativeShellMode = false,
  externalMode,
  onModeChange,
}: OfficePrototypeViewProps) {
  const saved = useMemo(() => loadPersistedOfficeWorkspace(), []);

  const [mode, setModeState] = useState<OfficeAppMode>(externalMode || 'word');
  const setMode = (next: OfficeAppMode) => {
    setModeState(next);
    onModeChange?.(next);
  };
  useEffect(() => {
    if (externalMode && externalMode !== mode) {
      setModeState(externalMode);
    }
  }, [externalMode]);

  const [subTab, setSubTab] = useState<RibbonSubTab>('Главная');
  const [splitView, setSplitView] = useState(false);
  const [devicePreview, setDevicePreview] = useState<'windows' | 'android'>('windows');
  const [canvasZoom, setCanvasZoom] = useState<number>(100);
  const [readOnlyMode, setReadOnlyMode] = useState(false);
  const [focusMode, setFocusMode] = useState(false);
  const [shortcutsOpen, setShortcutsOpen] = useState(false);

  // Word state
  const [wordTitle, setWordTitle] = useState(saved?.wordTitle || 'Документ_1.docx');
  const [wordText, setWordText] = useState(saved?.wordText || INITIAL_WORD);
  const [wordBaseline] = useState(saved?.wordText || INITIAL_WORD);
  const [wordBold, setWordBold] = useState(false);
  const [wordItalic, setWordItalic] = useState(false);
  const [wordUnderline, setWordUnderline] = useState(false);
  const [wordStrike, setWordStrike] = useState(false);
  const [wordAlign, setWordAlign] = useState<'left' | 'center' | 'right'>('left');
  const [wordColor, setWordColor] = useState<'#1E2430' | '#185ABD' | '#107C41' | '#B91C1C'>('#1E2430');
  const [wordFontFamily, setWordFontFamily] = useState(saved?.wordFontFamily || 'Manrope, sans-serif');
  const [wordFontSize, setWordFontSize] = useState<number>(saved?.wordFontSize || 14);
  const [wordLineHeight, setWordLineHeight] = useState<number>(1.6);
  const [wordOrientation, setWordOrientation] = useState<'portrait' | 'landscape'>(
    saved?.wordOrientation || 'portrait'
  );
  const [wordMargin, setWordMargin] = useState<'normal' | 'narrow' | 'wide'>(
    saved?.wordMargin || 'normal'
  );
  const [wordHeaderText, setWordHeaderText] = useState(
    saved?.wordHeaderText || 'OmniOffice · Локальный документ Омникора'
  );
  const [showRuler, setShowRuler] = useState(true);
  const [showWordOutline, setShowWordOutline] = useState(false);
  const [showTrackChanges, setShowTrackChanges] = useState(false);
  const [showFindReplace, setShowFindReplace] = useState(false);
  const [findQuery, setFindQuery] = useState('');
  const [replaceQuery, setReplaceQuery] = useState('');

  // Excel multi-sheet state
  const [excelTitle, setExcelTitle] = useState(saved?.excelTitle || 'План_Сборки.xlsx');
  const [sheets, setSheets] = useState<ExcelSheetData[]>(
    saved?.excelSheets && saved.excelSheets.length > 0 ? saved.excelSheets : INITIAL_SHEETS
  );
  const [activeSheetId, setActiveSheetId] = useState<string>(
    saved?.activeSheetId || INITIAL_SHEETS[0].id
  );
  const [renamingSheetId, setRenamingSheetId] = useState<string | null>(null);
  const [renameSheetDraft, setRenameSheetDraft] = useState('');
  const [selectedCell, setSelectedCell] = useState<string>('C7');
  const [excelRowCount, setExcelRowCount] = useState<number>(DEFAULT_EXCEL_ROWS);
  const [excelColCount, setExcelColCount] = useState<number>(DEFAULT_EXCEL_COLS);
  const [excelNumberFormat, setExcelNumberFormat] = useState<'general' | 'rub' | 'percent'>(
    saved?.excelNumberFormat || 'general'
  );
  const [showExcelFormulas, setShowExcelFormulas] = useState(false);
  const [showExcelGridlines, setShowExcelGridlines] = useState(true);
  const [freezeExcelHeader, setFreezeExcelHeader] = useState(true);
  const [conditionalFormatting, setConditionalFormatting] = useState(false);
  const [showExcelChart, setShowExcelChart] = useState(false);
  const [excelChartType, setExcelChartType] = useState<ExcelChartType>('bar');
  const [excelFilterQuery, setExcelFilterQuery] = useState('');

  // Slides state
  const [slidesTitle, setSlidesTitle] = useState(saved?.slidesTitle || 'Архитектура.pptx');
  const [slides, setSlides] = useState<SlideDocumentItem[]>(
    saved?.slides && saved.slides.length > 0 ? saved.slides : INITIAL_SLIDES
  );
  const [activeSlideIdx, setActiveSlideIdx] = useState(0);
  const [slideTheme, setSlideTheme] = useState<'cobalt' | 'slate' | 'warm'>(
    saved?.slideTheme || 'cobalt'
  );
  const [slideAspect, setSlideAspect] = useState<'16:9' | '4:3'>(saved?.slideAspect || '16:9');
  const [showSlideNotes, setShowSlideNotes] = useState(true);
  const [isPresenting, setIsPresenting] = useState(false);
  const [presenterAutoPlay, setPresenterAutoPlay] = useState(false);
  const [presenterElapsedSec, setPresenterElapsedSec] = useState(0);

  // Side drawers: Snapshots / Comments / WebDAV
  const [rightPanel, setRightPanel] = useState<'none' | 'snapshots' | 'comments' | 'webdav'>('none');
  const [snapshots, setSnapshots] = useState<LocalVersionSnapshot[]>(() => loadSnapshots());
  const [snapshotLabel, setSnapshotLabel] = useState('');
  const [diffTargetId, setDiffTargetId] = useState<string | null>(null);

  const [comments, setComments] = useState<ReviewCommentItem[]>(
    saved?.comments || INITIAL_COMMENTS
  );
  const [newCommentText, setNewCommentText] = useState('');

  // WebDAV state (password strictly in memory, never stored in localStorage)
  const [webDav, setWebDav] = useState<WebDavConfig>(
    saved?.webDav || {
      endpointUrl: '',
      username: '',
      remoteFolder: 'OmniOffice',
    }
  );
  const [webDavPassword, setWebDavPassword] = useState('');
  const [isSyncingWebDav, setIsSyncingWebDav] = useState(false);

  // Real-Time Multi-Tab Collaboration via BroadcastChannel
  const [liveSyncCount, setLiveSyncCount] = useState<number>(0);

  // Undo / Redo history stacks
  const [wordUndo, setWordUndo] = useState<string[]>([]);
  const [wordRedo, setWordRedo] = useState<string[]>([]);
  const [excelUndo, setExcelUndo] = useState<ExcelSheetData[][]>([]);
  const [excelRedo, setExcelRedo] = useState<ExcelSheetData[][]>([]);
  const [slidesUndo, setSlidesUndo] = useState<SlideDocumentItem[][]>([]);
  const [slidesRedo, setSlidesRedo] = useState<SlideDocumentItem[][]>([]);

  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const wordEditorRef = useRef<HTMLTextAreaElement | null>(null);

  const activeSheet = useMemo(
    () => sheets.find((s) => s.id === activeSheetId) || sheets[0],
    [sheets, activeSheetId]
  );
  const grid = activeSheet.grid;

  useEffect(() => {
    setDiffTargetId(null);
  }, [mode]);

  // Handle incoming file opened directly from Google Drive Explorer
  useEffect(() => {
    if (!incomingDocument) return;
    if (incomingDocument.targetMode === 'word' && incomingDocument.wordText !== undefined) {
      setWordTitle(incomingDocument.title);
      setWordText(incomingDocument.wordText);
      setMode('word');
    } else if (incomingDocument.targetMode === 'excel' && incomingDocument.excelSheets?.length) {
      setExcelTitle(incomingDocument.title);
      setSheets(incomingDocument.excelSheets);
      setActiveSheetId(incomingDocument.excelSheets[0].id);
      setMode('excel');
    } else if (incomingDocument.targetMode === 'powerpoint' && incomingDocument.slides?.length) {
      setSlidesTitle(incomingDocument.title);
      setSlides(incomingDocument.slides);
      setActiveSlideIdx(0);
      setMode('powerpoint');
    }
    onConsumeIncomingDocument?.();
  }, [incomingDocument, onConsumeIncomingDocument]);

  // Local-First auto-save (debounced) — survives page reloads with zero Google dependency
  useEffect(() => {
    const timer = window.setTimeout(() => {
      savePersistedOfficeWorkspace({
        version: 2,
        wordTitle,
        wordText,
        wordFontFamily,
        wordFontSize,
        wordOrientation,
        wordMargin,
        wordHeaderText,
        excelTitle,
        excelSheets: sheets,
        activeSheetId,
        excelNumberFormat,
        slidesTitle,
        slides,
        slideTheme,
        slideAspect,
        comments,
        webDav,
        updatedAt: new Date().toISOString(),
      });
    }, 250);
    return () => window.clearTimeout(timer);
  }, [
    wordTitle,
    wordText,
    wordFontFamily,
    wordFontSize,
    wordOrientation,
    wordMargin,
    wordHeaderText,
    excelTitle,
    sheets,
    activeSheetId,
    excelNumberFormat,
    slidesTitle,
    slides,
    slideTheme,
    slideAspect,
    comments,
    webDav,
  ]);

  // BroadcastChannel multi-tab sync
  useEffect(() => {
    if (typeof BroadcastChannel === 'undefined') return;
    const channel = new BroadcastChannel('omnioffice_live_collab_v1');
    channel.onmessage = (ev) => {
      const msg = ev.data as { type?: string; payload?: unknown };
      if (msg.type === 'word_update' && typeof msg.payload === 'string') {
        setWordText(msg.payload);
        setLiveSyncCount((c) => c + 1);
      } else if (msg.type === 'excel_sheets_update' && Array.isArray(msg.payload)) {
        setSheets(msg.payload as ExcelSheetData[]);
        setLiveSyncCount((c) => c + 1);
      } else if (msg.type === 'slides_update' && Array.isArray(msg.payload)) {
        setSlides(msg.payload as SlideDocumentItem[]);
        setLiveSyncCount((c) => c + 1);
      }
    };
    return () => channel.close();
  }, []);

  const broadcastChange = (
    type: 'word_update' | 'excel_sheets_update' | 'slides_update',
    payload: unknown
  ) => {
    if (typeof BroadcastChannel === 'undefined') return;
    try {
      const ch = new BroadcastChannel('omnioffice_live_collab_v1');
      ch.postMessage({ type, payload });
      ch.close();
    } catch {
      // ignore if unsupported
    }
  };

  // Sync live documents back to App for ZIP & Google Drive OmniOffice folder saving
  useEffect(() => {
    onSyncExportData({
      wordTitle: wordTitle.replace(/\.docx$/i, ''),
      wordContent: resolveLiveWordFormulas(wordText, grid),
      excelTitle: excelTitle.replace(/\.xlsx$/i, ''),
      excelCsv: gridToCsv(grid, excelRowCount, excelColCount),
      excelSheets: sheets,
      slidesTitle: slidesTitle.replace(/\.pptx$/i, ''),
      slides,
      slidesJson: JSON.stringify(slides, null, 2),
    });
  }, [
    wordTitle,
    wordText,
    excelTitle,
    grid,
    excelRowCount,
    excelColCount,
    sheets,
    slidesTitle,
    slides,
    onSyncExportData,
  ]);

  // Presenter keyboard controls + elapsed timer + optional 5s auto-play
  useEffect(() => {
    if (!isPresenting) {
      setPresenterAutoPlay(false);
      setPresenterElapsedSec(0);
      return;
    }
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setIsPresenting(false);
      if (e.key === 'ArrowRight' || e.key === ' ') {
        setActiveSlideIdx((idx) => Math.min(slides.length - 1, idx + 1));
      }
      if (e.key === 'ArrowLeft') {
        setActiveSlideIdx((idx) => Math.max(0, idx - 1));
      }
    };
    window.addEventListener('keydown', onKey);
    const clock = window.setInterval(() => {
      setPresenterElapsedSec((sec) => sec + 1);
    }, 1000);
    return () => {
      window.removeEventListener('keydown', onKey);
      window.clearInterval(clock);
    };
  }, [isPresenting, slides.length]);

  useEffect(() => {
    if (!isPresenting || !presenterAutoPlay) return;
    const timer = window.setInterval(() => {
      setActiveSlideIdx((idx) => (idx + 1) % slides.length);
    }, 5000);
    return () => window.clearInterval(timer);
  }, [isPresenting, presenterAutoPlay, slides.length]);

  const activeSlide = slides[activeSlideIdx] || slides[0];
  const meta = MODULE_ACCENTS[mode];

  // Mutators with Undo / Redo history tracking
  const handleWordChange = (next: string, recordHistory = true) => {
    if (recordHistory && next !== wordText) {
      setWordUndo((prev) => [...prev.slice(-24), wordText]);
      setWordRedo([]);
    }
    setWordText(next);
    broadcastChange('word_update', next);
  };

  const updateActiveSheetGrid = (updater: (prev: CellGrid) => CellGrid) => {
    setSheets((prevSheets) => {
      setExcelUndo((hist) => [...hist.slice(-24), prevSheets]);
      setExcelRedo([]);
      const updated = prevSheets.map((sh) =>
        sh.id === activeSheet.id ? { ...sh, grid: updater(sh.grid) } : sh
      );
      broadcastChange('excel_sheets_update', updated);
      return updated;
    });
  };

  const updateSlidesWithHistory = (nextSlides: SlideDocumentItem[]) => {
    setSlidesUndo((hist) => [...hist.slice(-24), slides]);
    setSlidesRedo([]);
    setSlides(nextSlides);
    broadcastChange('slides_update', nextSlides);
  };

  const canUndo =
    mode === 'word'
      ? wordUndo.length > 0
      : mode === 'excel'
        ? excelUndo.length > 0
        : mode === 'powerpoint'
          ? slidesUndo.length > 0
          : false;

  const canRedo =
    mode === 'word'
      ? wordRedo.length > 0
      : mode === 'excel'
        ? excelRedo.length > 0
        : mode === 'powerpoint'
          ? slidesRedo.length > 0
          : false;

  const handleUndo = () => {
    if (mode === 'word' && wordUndo.length > 0) {
      const previous = wordUndo[wordUndo.length - 1];
      setWordUndo((prev) => prev.slice(0, -1));
      setWordRedo((prev) => [...prev.slice(-24), wordText]);
      setWordText(previous);
      broadcastChange('word_update', previous);
    } else if (mode === 'excel' && excelUndo.length > 0) {
      const previous = excelUndo[excelUndo.length - 1];
      setExcelUndo((prev) => prev.slice(0, -1));
      setExcelRedo((prev) => [...prev.slice(-24), sheets]);
      setSheets(previous);
      broadcastChange('excel_sheets_update', previous);
    } else if (mode === 'powerpoint' && slidesUndo.length > 0) {
      const previous = slidesUndo[slidesUndo.length - 1];
      setSlidesUndo((prev) => prev.slice(0, -1));
      setSlidesRedo((prev) => [...prev.slice(-24), slides]);
      setSlides(previous);
      broadcastChange('slides_update', previous);
    }
  };

  const handleRedo = () => {
    if (mode === 'word' && wordRedo.length > 0) {
      const nextVal = wordRedo[wordRedo.length - 1];
      setWordRedo((prev) => prev.slice(0, -1));
      setWordUndo((prev) => [...prev.slice(-24), wordText]);
      setWordText(nextVal);
      broadcastChange('word_update', nextVal);
    } else if (mode === 'excel' && excelRedo.length > 0) {
      const nextVal = excelRedo[excelRedo.length - 1];
      setExcelRedo((prev) => prev.slice(0, -1));
      setExcelUndo((prev) => [...prev.slice(-24), sheets]);
      setSheets(nextVal);
      broadcastChange('excel_sheets_update', nextVal);
    } else if (mode === 'powerpoint' && slidesRedo.length > 0) {
      const nextVal = slidesRedo[slidesRedo.length - 1];
      setSlidesRedo((prev) => prev.slice(0, -1));
      setSlidesUndo((prev) => [...prev.slice(-24), slides]);
      setSlides(nextVal);
      broadcastChange('slides_update', nextVal);
    }
  };

  const handleApplyTemplate = (tpl: OfficeDocumentTemplate) => {
    if (tpl.target === 'word' && tpl.wordText) {
      setWordTitle(tpl.title);
      handleWordChange(tpl.wordText);
      setMode('word');
    } else if (tpl.target === 'excel' && tpl.excelSheets) {
      setExcelTitle(tpl.title);
      setExcelUndo((hist) => [...hist.slice(-24), sheets]);
      setExcelRedo([]);
      setSheets(tpl.excelSheets);
      setActiveSheetId(tpl.excelSheets[0].id);
      broadcastChange('excel_sheets_update', tpl.excelSheets);
      setMode('excel');
    } else if (tpl.target === 'powerpoint' && tpl.slides) {
      setSlidesTitle(tpl.title);
      updateSlidesWithHistory(tpl.slides);
      setActiveSlideIdx(0);
      setMode('powerpoint');
    }
    onNotify(`Применён шаблон «${tpl.name}».`);
  };

  const handleCellChange = (cellId: string, nextVal: string) => {
    updateActiveSheetGrid((prev) => ({ ...prev, [cellId]: nextVal }));
  };

  const focusExcelCell = (nextRef: string) => {
    setSelectedCell(nextRef);
    window.setTimeout(() => {
      const el = document.querySelector<HTMLInputElement>(`input[data-cell-ref="${nextRef}"]`);
      el?.focus();
    }, 10);
  };

  const handleExcelCellKeyDown = (
    e: React.KeyboardEvent<HTMLInputElement>,
    rowNum: number,
    colIdx: number
  ) => {
    if (e.key === 'Enter') {
      e.preventDefault();
      const nextRow = e.shiftKey
        ? Math.max(1, rowNum - 1)
        : Math.min(excelRowCount, rowNum + 1);
      focusExcelCell(`${colIndexToLetter(colIdx)}${nextRow}`);
    } else if (e.key === 'Tab') {
      e.preventDefault();
      const nextCol = e.shiftKey
        ? Math.max(0, colIdx - 1)
        : Math.min(excelColCount - 1, colIdx + 1);
      focusExcelCell(`${colIndexToLetter(nextCol)}${rowNum}`);
    } else if (e.key === 'Escape') {
      (e.target as HTMLInputElement).blur();
    }
  };

  const handleExcelCellPaste = (
    e: React.ClipboardEvent<HTMLInputElement>,
    startRow: number,
    startCol: number
  ) => {
    const pasted = e.clipboardData.getData('text/plain');
    if (!pasted || (!pasted.includes('\t') && !pasted.includes('\n'))) return;
    e.preventDefault();
    const rows = pasted.split(/\r?\n/).filter((r) => r.length > 0);
    updateActiveSheetGrid((prev) => {
      const next = { ...prev };
      rows.forEach((line, rOff) => {
        const cols = line.split('\t');
        cols.forEach((val, cOff) => {
          const targetCol = startCol + cOff;
          const targetRow = startRow + rOff;
          if (targetCol < 12 && targetRow <= 30) {
            next[`${colIndexToLetter(targetCol)}${targetRow}`] = val.trim();
          }
        });
      });
      return next;
    });
    const neededRows = Math.min(30, startRow + rows.length - 1);
    if (neededRows > excelRowCount) setExcelRowCount(neededRows);
    onNotify(`Вставлен диапазон (${rows.length} строк) из буфера обмена.`);
  };

  const handleAddSheet = () => {
    const newId = `sheet-${Date.now()}`;
    const nextSheet: ExcelSheetData = {
      id: newId,
      name: `Лист ${sheets.length + 1}`,
      grid: {
        A1: 'Позиция',
        B1: 'Категория',
        C1: 'Значение',
        D1: 'Комментарий',
        E1: 'Статус',
        A2: 'Новая строка',
        B2: 'Омникор',
        C2: '10',
        D2: 'Локально',
        E2: 'Черновик',
        A7: 'ИТОГО',
        C7: '=SUM(C2:C6)',
      },
    };
    const next = [...sheets, nextSheet];
    setSheets(next);
    setActiveSheetId(newId);
    broadcastChange('excel_sheets_update', next);
    onNotify(`Добавлен лист «${nextSheet.name}».`);
  };

  const handleCommitSheetRename = () => {
    if (!renamingSheetId) return;
    const clean = renameSheetDraft.trim();
    if (clean) {
      const next = sheets.map((s) =>
        s.id === renamingSheetId ? { ...s, name: clean.slice(0, 31) } : s
      );
      setSheets(next);
      broadcastChange('excel_sheets_update', next);
      onNotify(`Лист переименован в «${clean.slice(0, 31)}».`);
    }
    setRenamingSheetId(null);
  };

  const handleDeleteActiveSheet = () => {
    if (sheets.length <= 1) return;
    const removedName = activeSheet.name;
    const next = sheets.filter((s) => s.id !== activeSheet.id);
    setSheets(next);
    setActiveSheetId(next[0].id);
    broadcastChange('excel_sheets_update', next);
    onNotify(`Лист «${removedName}» удалён.`);
  };

  // Real OpenXML & Handout Exports
  const handleExportDocx = async () => {
    const cleanName = wordTitle.endsWith('.docx') ? wordTitle : `${wordTitle}.docx`;
    const resolvedWord = resolveLiveWordFormulas(wordText, grid);
    const blob = await buildDocxBlob(wordTitle, resolvedWord);
    triggerDownload(blob, cleanName);
    onNotify(`Экспортирован валидный OpenXML документ ${cleanName} (с вычислением живых формул).`);
  };

  const handleExportXlsx = async () => {
    const cleanName = excelTitle.endsWith('.xlsx') ? excelTitle : `${excelTitle}.xlsx`;
    const blob = await buildXlsxBlob(sheets);
    triggerDownload(blob, cleanName);
    onNotify(`Экспортирована книга Excel ${cleanName} (листов: ${sheets.length}).`);
  };

  const handleExportCsv = () => {
    const csv = gridToCsv(grid, excelRowCount, excelColCount);
    triggerDownload(new Blob([csv], { type: 'text/csv;charset=utf-8' }), `${activeSheet.name}.csv`);
    onNotify(`Лист «${activeSheet.name}» сохранён в CSV.`);
  };

  const handleExportPptx = async () => {
    const cleanName = slidesTitle.endsWith('.pptx') ? slidesTitle : `${slidesTitle}.pptx`;
    const blob = await buildPptxBlob(slides);
    triggerDownload(blob, cleanName);
    onNotify(`Экспортирована презентация OpenXML ${cleanName} (слайдов: ${slides.length}).`);
  };

  const handleExportSlidesHtmlHandout = () => {
    const html = buildSlidesHtmlHandout(slidesTitle, slides);
    const cleanName = `${slidesTitle.replace(/\.pptx$/i, '')}_Handout.html`;
    triggerDownload(new Blob([html], { type: 'text/html;charset=utf-8' }), cleanName);
    onNotify(`Скачан HTML-раздаточный материал ${cleanName}.`);
  };

  // Full Single-File Workspace Backup (.omnioffice.json) for zero-Google Windows <-> Android transfer
  const handleExportWorkspaceBackup = () => {
    const backup = {
      format: 'omnioffice-backup-v1',
      exportedAt: new Date().toISOString(),
      wordTitle,
      wordText,
      excelTitle,
      excelSheets: sheets,
      slidesTitle,
      slides,
      comments,
      snapshots,
    };
    triggerDownload(
      new Blob([JSON.stringify(backup, null, 2)], { type: 'application/json;charset=utf-8' }),
      'OmniOffice_Workspace.omnioffice.json'
    );
    onNotify('Скачан полный бэкап рабочего пространства OmniOffice_Workspace.omnioffice.json.');
  };

  // Real Local File Import (.docx, .xlsx, .pptx, .csv, .md, .txt, .json, .omnioffice.json)
  const handleLocalFileSelected = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    const lower = file.name.toLowerCase();

    try {
      if (lower.endsWith('.docx')) {
        const text = await extractDocxText(await file.arrayBuffer());
        setWordTitle(file.name);
        handleWordChange(text);
        setMode('word');
        onNotify(`Импортирован Word-документ «${file.name}».`);
      } else if (lower.endsWith('.xlsx')) {
        const parsedSheets = await parseXlsxBuffer(await file.arrayBuffer());
        setExcelTitle(file.name);
        setSheets(parsedSheets);
        setActiveSheetId(parsedSheets[0].id);
        broadcastChange('excel_sheets_update', parsedSheets);
        setMode('excel');
        onNotify(`Импортирована книга Excel «${file.name}» (листов: ${parsedSheets.length}).`);
      } else if (lower.endsWith('.csv')) {
        const parsedGrid = parseCsvToGrid(await file.text());
        const newSheet: ExcelSheetData = {
          id: `sheet-csv-${Date.now()}`,
          name: file.name.replace(/\.csv$/i, '').slice(0, 28) || 'CSV',
          grid: parsedGrid,
        };
        setExcelTitle(file.name);
        setSheets([newSheet]);
        setActiveSheetId(newSheet.id);
        broadcastChange('excel_sheets_update', [newSheet]);
        setMode('excel');
        onNotify(`Импортирована CSV-таблица «${file.name}».`);
      } else if (lower.endsWith('.pptx')) {
        const parsedSlides = await parsePptxBuffer(await file.arrayBuffer());
        if (parsedSlides.length > 0) {
          setSlidesTitle(file.name);
          updateSlidesWithHistory(parsedSlides);
          setActiveSlideIdx(0);
          setMode('powerpoint');
          onNotify(`Импортирована презентация «${file.name}» (слайдов: ${parsedSlides.length}).`);
        }
      } else if (lower.endsWith('.json')) {
        const text = await file.text();
        const parsed = JSON.parse(text);
        if (parsed?.format === 'omnioffice-backup-v1') {
          if (parsed.wordTitle) setWordTitle(parsed.wordTitle);
          if (typeof parsed.wordText === 'string') handleWordChange(parsed.wordText);
          if (parsed.excelTitle) setExcelTitle(parsed.excelTitle);
          if (Array.isArray(parsed.excelSheets) && parsed.excelSheets.length > 0) {
            setSheets(parsed.excelSheets);
            setActiveSheetId(parsed.excelSheets[0].id);
          }
          if (parsed.slidesTitle) setSlidesTitle(parsed.slidesTitle);
          if (Array.isArray(parsed.slides) && parsed.slides.length > 0) {
            setSlides(parsed.slides);
            setActiveSlideIdx(0);
          }
          if (Array.isArray(parsed.comments)) setComments(parsed.comments);
          if (Array.isArray(parsed.snapshots)) setSnapshots(parsed.snapshots);
          onNotify(`Восстановлено полное рабочее пространство из «${file.name}».`);
        } else if (Array.isArray(parsed) && parsed[0]?.title) {
          setSlidesTitle(file.name);
          updateSlidesWithHistory(parsed as SlideDocumentItem[]);
          setActiveSlideIdx(0);
          setMode('powerpoint');
          onNotify(`Импортирован JSON слайдов «${file.name}».`);
        } else {
          setWordTitle(file.name);
          handleWordChange(text);
          setMode('word');
          onNotify(`Открыт JSON-файл «${file.name}» в OmniWord.`);
        }
      } else {
        const text = await file.text();
        setWordTitle(file.name);
        handleWordChange(text);
        setMode('word');
        onNotify(`Открыт текстовый файл «${file.name}» в OmniWord.`);
      }
    } catch (err) {
      onNotify(
        err instanceof Error
          ? `Ошибка импорта файла: ${err.message}`
          : 'Не удалось прочитать выбранный файл.'
      );
    }
  };

  // Word Find & Replace
  const handleReplaceAllWord = () => {
    if (!findQuery) return;
    const parts = wordText.split(findQuery);
    if (parts.length <= 1) {
      onNotify(`Совпадений «${findQuery}» в документе не найдено.`);
      return;
    }
    handleWordChange(parts.join(replaceQuery));
    onNotify(`Выполнено замен: ${parts.length - 1}.`);
  };

  // Macros
  const handleRunMacro = (macroId: string, target: 'word' | 'excel', name: string) => {
    if (target === 'word') {
      const next = runWordMacro(macroId, wordText);
      handleWordChange(next);
      setMode('word');
      onNotify(`Макрос выполнен: «${name}».`);
    } else {
      updateActiveSheetGrid((prev) => runExcelMacro(macroId, prev, excelColCount));
      setMode('excel');
      onNotify(`Макрос выполнен: «${name}».`);
    }
  };

  // Slides actions
  const handleAddSlide = () => {
    const nextNum = slides.length + 1;
    const updated: SlideDocumentItem[] = [
      ...slides,
      {
        id: `slide-${Date.now()}`,
        title: `Слайд ${nextNum}: Новый раздел Омникора`,
        subtitle: 'Windows + Android · Local-First OpenXML',
        body: '• Добавьте ключевые тезисы\n• Экспортируйте напрямую в .pptx или HTML-раздатку',
        notes: '',
        layout: 'bullets',
      },
    ];
    updateSlidesWithHistory(updated);
    setActiveSlideIdx(updated.length - 1);
  };

  const handleDuplicateSlide = () => {
    const copy: SlideDocumentItem = {
      ...activeSlide,
      id: `slide-dup-${Date.now()}`,
      title: `${activeSlide.title} (копия)`,
    };
    const updated = [
      ...slides.slice(0, activeSlideIdx + 1),
      copy,
      ...slides.slice(activeSlideIdx + 1),
    ];
    updateSlidesWithHistory(updated);
    setActiveSlideIdx(activeSlideIdx + 1);
    onNotify('Слайд продублирован.');
  };

  const handleMoveSlide = (direction: -1 | 1) => {
    const targetIdx = activeSlideIdx + direction;
    if (targetIdx < 0 || targetIdx >= slides.length) return;
    const updated = [...slides];
    const [moved] = updated.splice(activeSlideIdx, 1);
    updated.splice(targetIdx, 0, moved);
    updateSlidesWithHistory(updated);
    setActiveSlideIdx(targetIdx);
  };

  const handleDeleteActiveSlide = () => {
    if (slides.length <= 1) return;
    const updated = slides.filter((_, idx) => idx !== activeSlideIdx);
    updateSlidesWithHistory(updated);
    setActiveSlideIdx(Math.max(0, activeSlideIdx - 1));
  };

  const handleChangeSlideLayout = (layout: 'title' | 'bullets' | 'two-col' | 'metrics') => {
    const updated = slides.map((s, i) => (i === activeSlideIdx ? { ...s, layout } : s));
    updateSlidesWithHistory(updated);
  };

  // New blank document / Reset workspace
  const handleNewBlankDocument = () => {
    if (mode === 'word') {
      setWordTitle('Новый_Документ.docx');
      handleWordChange('# Новый документ OmniWord\n\n');
      onNotify('Создан новый пустой документ Word.');
    } else if (mode === 'excel') {
      const fresh: ExcelSheetData = {
        id: `sheet-new-${Date.now()}`,
        name: 'Лист 1',
        grid: { A1: 'Название', B1: 'Описание', C1: 'Значение', D1: 'Ед.', E1: 'Итог' },
      };
      setExcelTitle('Новая_Книга.xlsx');
      setSheets([fresh]);
      setActiveSheetId(fresh.id);
      broadcastChange('excel_sheets_update', [fresh]);
      onNotify('Создана новая пустая книга Excel.');
    } else if (mode === 'powerpoint') {
      const freshSlide: SlideDocumentItem = {
        id: `slide-new-${Date.now()}`,
        title: 'Новая презентация OmniSlides',
        subtitle: 'Подзаголовок презентации',
        body: '• Первый тезис\n• Второй тезис',
        notes: '',
        layout: 'title',
      };
      setSlidesTitle('Новая_Презентация.pptx');
      updateSlidesWithHistory([freshSlide]);
      setActiveSlideIdx(0);
      onNotify('Создана новая презентация.');
    }
  };

  const handleResetWorkspaceToTemplates = () => {
    clearPersistedOfficeWorkspace();
    setWordTitle('ТЗ_Омникор.docx');
    handleWordChange(INITIAL_WORD);
    setExcelTitle('План_Сборки.xlsx');
    setSheets(INITIAL_SHEETS);
    setActiveSheetId(INITIAL_SHEETS[0].id);
    setExcelColCount(DEFAULT_EXCEL_COLS);
    setExcelRowCount(DEFAULT_EXCEL_ROWS);
    setSlidesTitle('Архитектура.pptx');
    setSlides(INITIAL_SLIDES);
    setActiveSlideIdx(0);
    setComments(INITIAL_COMMENTS);
    onNotify('Документы сброшены к исходным шаблонам OmniOffice.');
  };

  // Local Time-Travel Snapshots
  const handleSaveLocalSnapshot = () => {
    const docKey = mode === 'excel' ? 'excel' : mode === 'powerpoint' ? 'slides' : 'word';
    const payload =
      docKey === 'excel'
        ? JSON.stringify(sheets, null, 2)
        : docKey === 'slides'
          ? JSON.stringify(slides, null, 2)
          : wordText;

    const snap: LocalVersionSnapshot = {
      id: `snap_${Date.now()}`,
      docKey,
      label:
        snapshotLabel.trim() ||
        `Снапшот ${docKey.toUpperCase()} (${new Date().toLocaleTimeString('ru-RU')})`,
      createdAt: new Date().toLocaleString('ru-RU'),
      summary: `${payload.length} симв.`,
      payload,
    };

    const next = [snap, ...snapshots].slice(0, 25);
    setSnapshots(next);
    try {
      localStorage.setItem(SNAPSHOTS_STORAGE_KEY, JSON.stringify(next));
    } catch {
      // ignore quota error
    }
    setSnapshotLabel('');
    onNotify(`Сохранён локальный снапшот «${snap.label}».`);
  };

  const handleRestoreSnapshot = (snap: LocalVersionSnapshot) => {
    if (snap.docKey === 'word') {
      handleWordChange(snap.payload);
      setMode('word');
    } else if (snap.docKey === 'excel') {
      try {
        const parsed = JSON.parse(snap.payload);
        if (Array.isArray(parsed)) {
          setSheets(parsed as ExcelSheetData[]);
          setActiveSheetId((parsed[0] as ExcelSheetData).id);
          broadcastChange('excel_sheets_update', parsed);
        } else {
          updateActiveSheetGrid(() => parsed as CellGrid);
        }
        setMode('excel');
      } catch {
        // ignore invalid json
      }
    } else if (snap.docKey === 'slides') {
      try {
        const parsed = JSON.parse(snap.payload) as SlideDocumentItem[];
        updateSlidesWithHistory(parsed);
        setMode('powerpoint');
      } catch {
        // ignore invalid json
      }
    }
    onNotify(`Восстановлен снапшот «${snap.label}».`);
  };

  // Comments
  const docComments = useMemo(
    () =>
      comments.filter((c) =>
        mode === 'excel'
          ? c.docType === 'excel'
          : mode === 'powerpoint'
            ? c.docType === 'powerpoint'
            : c.docType === 'word'
      ),
    [comments, mode]
  );

  const handleAddComment = () => {
    if (!newCommentText.trim()) return;
    const targetDoc: 'word' | 'excel' | 'powerpoint' =
      mode === 'excel' ? 'excel' : mode === 'powerpoint' ? 'powerpoint' : 'word';
    const item: ReviewCommentItem = {
      id: `cmt-${Date.now()}`,
      docType: targetDoc,
      author: 'Вы (Локально)',
      text: newCommentText.trim(),
      createdAt: new Date().toLocaleTimeString('ru-RU', { hour: '2-digit', minute: '2-digit' }),
      resolved: false,
    };
    setComments((prev) => [item, ...prev]);
    setNewCommentText('');
    onNotify('Комментарий добавлен к документу.');
  };

  // WebDAV Upload (Zero Google Services)
  const handleWebDavPush = async () => {
    if (!webDav.endpointUrl.trim()) {
      onNotify('Укажите URL вашего WebDAV / Nextcloud сервера.');
      return;
    }
    setIsSyncingWebDav(true);
    try {
      const adapter = new WebDavSyncAdapter(webDav, webDavPassword);
      if (mode === 'excel') {
        const blob = await buildXlsxBlob(sheets);
        const res = await adapter.saveFile(
          excelTitle.endsWith('.xlsx') ? excelTitle : `${excelTitle}.xlsx`,
          blob,
          'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        );
        onNotify(res.detail);
      } else if (mode === 'powerpoint') {
        const blob = await buildPptxBlob(slides);
        const res = await adapter.saveFile(
          slidesTitle.endsWith('.pptx') ? slidesTitle : `${slidesTitle}.pptx`,
          blob,
          'application/vnd.openxmlformats-officedocument.presentationml.presentation'
        );
        onNotify(res.detail);
      } else {
        const blob = await buildDocxBlob(wordTitle, resolveLiveWordFormulas(wordText, grid));
        const res = await adapter.saveFile(
          wordTitle.endsWith('.docx') ? wordTitle : `${wordTitle}.docx`,
          blob,
          'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
        );
        onNotify(res.detail);
      }
    } catch (err) {
      onNotify(
        err instanceof Error
          ? `Ошибка WebDAV: ${err.message}`
          : 'Не удалось подключиться к WebDAV-серверу (проверьте CORS и URL).'
      );
    } finally {
      setIsSyncingWebDav(false);
    }
  };

  // Live SVG Chart data from active Excel sheet
  const excelChartBars = useMemo(() => {
    const bars: Array<{ label: string; value: number }> = [];
    for (let r = 2; r <= excelRowCount; r += 1) {
      const label = (grid[`A${r}`] || '').trim();
      if (!label || /итого/i.test(label)) continue;
      const val = Number(evaluateCellValue(`C${r}`, grid));
      if (Number.isFinite(val) && val > 0) {
        bars.push({ label, value: val });
      }
    }
    return bars;
  }, [grid, excelRowCount]);

  // Conditional formatting min/max numeric threshold across numeric data rows
  const numericRangeBounds = useMemo(() => {
    const nums: number[] = [];
    for (let r = 2; r <= excelRowCount; r += 1) {
      if (/итого/i.test(grid[`A${r}`] || '')) continue;
      for (let c = 0; c < excelColCount; c += 1) {
        const ref = `${colIndexToLetter(c)}${r}`;
        const val = evaluateCellValue(ref, grid);
        const n = Number(val);
        if (val !== '' && Number.isFinite(n)) nums.push(n);
      }
    }
    if (nums.length < 2) return null;
    return { min: Math.min(...nums), max: Math.max(...nums) };
  }, [grid, excelRowCount, excelColCount]);

  // Word Outline + Readability + Track Changes
  const wordHeadings = useMemo(() => extractWordHeadings(wordText), [wordText]);
  const wordReadability = useMemo(() => computeWordReadability(wordText), [wordText]);
  const trackChangesDiff = useMemo(
    () => (showTrackChanges ? computeLineDiff(wordBaseline, wordText) : []),
    [showTrackChanges, wordBaseline, wordText]
  );
  const trackChangesSummary = useMemo(
    () => summarizeDiff(trackChangesDiff),
    [trackChangesDiff]
  );

  // Document live stats
  const docStats = useMemo(() => {
    if (mode === 'excel') {
      const entries = Object.values(grid).filter((v) => v.trim() !== '');
      const formulaCount = entries.filter((v) => v.trim().startsWith('=')).length;
      return `Листов: ${sheets.length} · Сетка: ${excelRowCount}×${excelColCount} · Ячеек: ${entries.length} · Формул: ${formulaCount}`;
    }
    if (mode === 'powerpoint') {
      const words = slides
        .map((s) => `${s.title} ${s.subtitle} ${s.body}`)
        .join(' ')
        .trim()
        .split(/\s+/)
        .filter(Boolean).length;
      return `Слайдов: ${slides.length} · Слов: ${words} · Формат: ${slideAspect}`;
    }
    return `Слов: ${wordReadability.words} · Уник.: ${wordReadability.uniqueWords} · Предл.: ${wordReadability.sentences} · ~${wordReadability.readingMinutes} мин чтения`;
  }, [mode, grid, sheets.length, excelRowCount, excelColCount, slides, slideAspect, wordReadability]);

  const docSnapshots = useMemo(
    () =>
      snapshots.filter((s) =>
        mode === 'excel'
          ? s.docKey === 'excel'
          : mode === 'powerpoint'
            ? s.docKey === 'slides'
            : s.docKey === 'word'
      ),
    [snapshots, mode]
  );

  const diffTarget = snapshots.find((s) => s.id === diffTargetId) || null;
  const currentPayloadForDiff =
    mode === 'excel'
      ? JSON.stringify(sheets, null, 2)
      : mode === 'powerpoint'
        ? JSON.stringify(slides, null, 2)
        : wordText;
  const diffLines = diffTarget ? computeLineDiff(diffTarget.payload, currentPayloadForDiff) : [];
  const diffStats = summarizeDiff(diffLines);

  const slideThemeClass =
    slideTheme === 'slate'
      ? 'bg-[#1E293B] text-white'
      : slideTheme === 'warm'
        ? 'bg-[#FAF8F5] text-[#1E2430]'
        : 'bg-white text-[#1E2430]';

  const wordPaddingClass =
    wordMargin === 'narrow'
      ? 'p-4 sm:p-5'
      : wordMargin === 'wide'
        ? 'p-8 sm:p-14'
        : 'p-6 sm:p-10';

  const resolvedWordPreview = useMemo(() => resolveLiveWordFormulas(wordText, grid), [wordText, grid]);
  const hasLiveWordFormulas = /\{\{\s*(?:Excel![A-Z]+\d+|=[^}]+)\s*\}\}/i.test(wordText);
  const openCommentsCount = docComments.filter((c) => !c.resolved).length;

  // Classic MS Office Keyboard Shortcuts (Ctrl+Z, Ctrl+Y, Ctrl+S, Ctrl+H, Ctrl+B/I/U)
  useEffect(() => {
    const onShortcut = (e: KeyboardEvent) => {
      if (!(e.ctrlKey || e.metaKey)) return;
      const key = e.key.toLowerCase();
      if (key === 's') {
        e.preventDefault();
        handleSaveLocalSnapshot();
      } else if (key === 'h' && mode === 'word') {
        e.preventDefault();
        setShowFindReplace(true);
      } else if (key === 'b' && mode === 'word') {
        e.preventDefault();
        setWordBold((v) => !v);
      } else if (key === 'i' && mode === 'word') {
        e.preventDefault();
        setWordItalic((v) => !v);
      } else if (key === 'u' && mode === 'word') {
        e.preventDefault();
        setWordUnderline((v) => !v);
      } else if (key === 'z' && !e.shiftKey && canUndo) {
        e.preventDefault();
        handleUndo();
      } else if ((key === 'y' || (key === 'z' && e.shiftKey)) && canRedo) {
        e.preventDefault();
        handleRedo();
      }
    };
    window.addEventListener('keydown', onShortcut);
    return () => window.removeEventListener('keydown', onShortcut);
  }, [mode, canUndo, canRedo, wordText, sheets, slides, snapshots, snapshotLabel]);

  const activeDocTitle =
    mode === 'excel' ? excelTitle : mode === 'powerpoint' ? slidesTitle : wordTitle;

  const setActiveDocTitle = (nextTitle: string) => {
    if (mode === 'excel') setExcelTitle(nextTitle);
    else if (mode === 'powerpoint') setSlidesTitle(nextTitle);
    else setWordTitle(nextTitle);
  };

  const activeSlideLayout = activeSlide.layout || 'bullets';

  return (
    <div
      className={
        nativeShellMode
          ? 'w-full flex-1 flex flex-col pb-16 md:pb-0'
          : 'mx-auto max-w-[1380px] p-4 sm:p-6 space-y-4'
      }
    >
      {/* Hidden local file importer */}
      <input
        ref={fileInputRef}
        type="file"
        accept=".docx,.xlsx,.pptx,.csv,.md,.txt,.json"
        onChange={handleLocalFileSelected}
        className="hidden"
        aria-label="Импорт локального офисного файла"
      />

      {/* Focus mode exit bar */}
      {focusMode && (
        <div className="flex items-center justify-between border-b border-[#CBD5E1] bg-white px-4 py-2 text-xs">
          <span className="font-semibold text-[#185ABD]">
            Фокус-режим · {activeDocTitle}
          </span>
          <button
            type="button"
            onClick={() => setFocusMode(false)}
            className="inline-flex items-center gap-1.5 rounded bg-[#185ABD] px-3 py-1 font-semibold text-white hover:bg-[#144A9C]"
          >
            <X className="h-3.5 w-3.5" aria-hidden="true" />
            <span>Выйти из фокус-режима</span>
          </button>
        </div>
      )}

      {/* Legacy non-native header (hidden in nativeShellMode) */}
      {!focusMode && !nativeShellMode && (
        <div className="flex flex-col gap-3 lg:flex-row lg:items-center lg:justify-between">
          <div>
            <h1 className="font-display text-lg font-semibold text-[#1E2430]">
              OmniOffice — Рабочий пакет MS Office (Word · Excel · PowerPoint)
            </h1>
            <p className="mt-0.5 text-xs text-[#525C6E]">
              Автосохранение на устройстве (без Google) · OpenXML .docx/.xlsx/.pptx · 16+ формул ·
              Windows + Android
              {liveSyncCount > 0 ? ` · Синхр. вкладок: ${liveSyncCount}` : ''}
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() => setDevicePreview((d) => (d === 'windows' ? 'android' : 'windows'))}
              className="inline-flex items-center gap-1.5 rounded-md border border-[#CBD5E1] bg-white px-3 py-1.5 text-xs font-medium text-[#334155]"
            >
              {devicePreview === 'windows' ? <Monitor className="h-3.5 w-3.5" /> : <Smartphone className="h-3.5 w-3.5" />}
              <span>{devicePreview === 'windows' ? 'Windows' : 'Android'}</span>
            </button>
          </div>
        </div>
      )}

      {/* Main Office Suite Window (Edge-to-Edge in nativeShellMode) */}
      <div
        className={
          nativeShellMode
            ? 'w-full flex-1 flex flex-col bg-white'
            : `mx-auto overflow-hidden rounded-lg border border-[#CBD5E1] bg-white shadow-xs transition-all ${
                devicePreview === 'android' ? 'max-w-[430px] border-2 border-[#334155]' : 'w-full'
              }`
        }
      >
        {/* MDI Open Document Tabs + Quick Access Bar */}
        {!focusMode && (
          <div
            className="flex items-center justify-between gap-2 px-2.5 pt-1.5 text-xs text-white overflow-x-auto transition-colors"
            style={{ backgroundColor: meta.color }}
          >
            <div className="flex items-center gap-1" role="tablist" aria-label="Открытые документы OmniOffice">
              {(
                [
                  { id: 'word', label: wordTitle, icon: FileText },
                  { id: 'excel', label: excelTitle, icon: FileSpreadsheet },
                  { id: 'powerpoint', label: slidesTitle, icon: Presentation },
                  { id: 'omnicore', label: 'Интеграции', icon: Waypoints },
                ] as const
              ).map((doc) => {
                const Icon = doc.icon;
                const active = mode === doc.id;
                return (
                  <button
                    key={doc.id}
                    type="button"
                    role="tab"
                    aria-selected={active}
                    onClick={() => setMode(doc.id)}
                    className={`inline-flex items-center gap-1.5 rounded-t-md px-3 py-2 font-medium transition-colors whitespace-nowrap shrink-0 min-h-[38px] ${
                      active
                        ? 'bg-[#F8FAFC] text-[#1E2430] font-semibold'
                        : 'text-white/85 hover:bg-white/15'
                    }`}
                  >
                    <Icon className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
                    <span className="max-w-[160px] truncate">{doc.label}</span>
                  </button>
                );
              })}
            </div>

            {/* Compact MS Office Quick Access Controls */}
            <div className="flex items-center gap-1 pb-1 shrink-0">
              <button
                type="button"
                onClick={handleUndo}
                disabled={!canUndo}
                title="Отменить (Ctrl+Z)"
                aria-label="Отменить (Ctrl+Z)"
                className="rounded p-1.5 text-white/90 hover:bg-white/15 disabled:opacity-35"
              >
                <Undo2 className="h-3.5 w-3.5" />
              </button>
              <button
                type="button"
                onClick={handleRedo}
                disabled={!canRedo}
                title="Повторить (Ctrl+Y)"
                aria-label="Повторить (Ctrl+Y)"
                className="rounded p-1.5 text-white/90 hover:bg-white/15 disabled:opacity-35"
              >
                <Redo2 className="h-3.5 w-3.5" />
              </button>
              <button
                type="button"
                onClick={() => fileInputRef.current?.click()}
                title="Открыть .docx / .xlsx / .pptx / .csv"
                className="inline-flex items-center gap-1 rounded bg-white/15 px-2 py-1 text-[11px] font-medium text-white hover:bg-white/25 whitespace-nowrap shrink-0"
              >
                <Upload className="h-3.5 w-3.5" aria-hidden="true" />
                <span className="hidden sm:inline">Открыть</span>
              </button>
              <button
                type="button"
                onClick={() =>
                  setRightPanel((cur) => (cur === 'snapshots' ? 'none' : 'snapshots'))
                }
                aria-pressed={rightPanel === 'snapshots'}
                title="Локальные версии и Diff"
                className={`inline-flex items-center gap-1 rounded px-2 py-1 text-[11px] font-medium whitespace-nowrap shrink-0 ${
                  rightPanel === 'snapshots'
                    ? 'bg-white text-[#1E2430]'
                    : 'bg-white/15 text-white hover:bg-white/25'
                }`}
              >
                <History className="h-3.5 w-3.5" aria-hidden="true" />
                <span className="hidden sm:inline">Версии ({docSnapshots.length})</span>
              </button>
              <button
                type="button"
                onClick={() => setSplitView((v) => !v)}
                aria-pressed={splitView}
                title="Split View (два документа рядом)"
                className={`hidden md:inline-flex items-center gap-1 rounded px-2 py-1 text-[11px] font-medium whitespace-nowrap shrink-0 ${
                  splitView ? 'bg-white text-[#1E2430]' : 'bg-white/15 text-white hover:bg-white/25'
                }`}
              >
                <Columns2 className="h-3.5 w-3.5" aria-hidden="true" />
                <span>Split</span>
              </button>
              <button
                type="button"
                onClick={() => setShortcutsOpen(true)}
                aria-label="Горячие клавиши MS Office"
                title="Горячие клавиши MS Office"
                className="hidden sm:inline-flex items-center justify-center rounded p-1.5 text-white/90 hover:bg-white/15"
              >
                <Keyboard className="h-3.5 w-3.5" />
              </button>
            </div>
          </div>
        )}

        {/* 7 Authentic MS Office Ribbon Sub-Tabs */}
        {!focusMode && (
          <div
            className="flex items-center gap-1 border-b border-[#E2E5EC] bg-[#F8FAFC] px-3 text-xs overflow-x-auto"
            role="tablist"
            aria-label="Вкладки ленты MS Office"
          >
            {(
              [
                { id: 'Файл', label: 'Файл' },
                { id: 'Главная', label: 'Главная' },
                { id: 'Вставка', label: 'Вставка' },
                { id: 'Контекст', label: meta.ribbonLabel },
                { id: 'Рецензирование', label: 'Рецензирование' },
                { id: 'Вид', label: 'Вид' },
                { id: 'Омникор', label: 'Омникор' },
              ] as const
            ).map((tab) => {
              const active = subTab === tab.id;
              return (
                <button
                  key={tab.id}
                  type="button"
                  role="tab"
                  aria-selected={active}
                  onClick={() => setSubTab(tab.id)}
                  className={`relative px-3 py-2.5 font-medium whitespace-nowrap shrink-0 transition-colors ${
                    active ? 'text-[#1E2430] font-semibold' : 'text-[#525C6E] hover:text-[#1E2430]'
                  }`}
                >
                  {tab.label}
                  {active && (
                    <span
                      className="absolute bottom-0 left-2 right-2 h-0.5"
                      style={{ backgroundColor: meta.color }}
                    />
                  )}
                </button>
              );
            })}
          </div>
        )}

        {/* Dynamic Ribbon Controls — 100% Real Actions for Every Single Sub-Tab */}
        {!focusMode && (
          <div className="flex flex-wrap items-center gap-2 border-b border-[#E2E5EC] bg-white px-3 py-2 text-xs min-h-[48px]">
            {/* === SUB-TAB: ФАЙЛ === */}
            {subTab === 'Файл' && (
              <>
                {mode !== 'omnicore' && (
                  <input
                    type="text"
                    value={activeDocTitle}
                    onChange={(e) => setActiveDocTitle(e.target.value)}
                    aria-label="Имя текущего файла"
                    title="Переименовать текущий документ"
                    className="w-44 rounded border border-[#CBD5E1] bg-[#F8FAFC] px-2 py-1 text-xs font-medium text-[#1E2430] focus:border-[#185ABD] focus:bg-white focus:outline-none"
                  />
                )}
                <button
                  type="button"
                  onClick={handleNewBlankDocument}
                  className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#1E2430] hover:bg-[#F3F4F6] whitespace-nowrap shrink-0"
                >
                  <FilePlus2 className="h-3.5 w-3.5 text-[#185ABD]" aria-hidden="true" />
                  <span>Новый</span>
                </button>
                <select
                  value=""
                  onChange={(e) => {
                    const found = OFFICE_TEMPLATES.find((t) => t.id === e.target.value);
                    if (found) handleApplyTemplate(found);
                  }}
                  aria-label="Создать из личного шаблона"
                  className="rounded border border-[#CBD5E1] bg-white px-2 py-1 text-xs font-medium text-[#1E2430] focus:border-[#185ABD] focus:outline-none"
                >
                  <option value="">Из шаблона...</option>
                  {OFFICE_TEMPLATES.map((tpl) => (
                    <option key={tpl.id} value={tpl.id}>
                      {tpl.name}
                    </option>
                  ))}
                </select>
                <button
                  type="button"
                  onClick={() => fileInputRef.current?.click()}
                  className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#1E2430] hover:bg-[#F3F4F6] whitespace-nowrap shrink-0"
                >
                  <Upload className="h-3.5 w-3.5 text-[#185ABD]" aria-hidden="true" />
                  <span>Импорт</span>
                </button>
                <div className="h-5 w-px bg-[#E2E5EC]" aria-hidden="true" />
                <button
                  type="button"
                  onClick={handleExportDocx}
                  className="inline-flex items-center gap-1 rounded px-2 py-1.5 font-medium text-[#185ABD] hover:bg-[#EFF6FF] whitespace-nowrap shrink-0"
                >
                  <Download className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>.docx</span>
                </button>
                <button
                  type="button"
                  onClick={handleExportXlsx}
                  className="inline-flex items-center gap-1 rounded px-2 py-1.5 font-medium text-[#107C41] hover:bg-[#ECFDF5] whitespace-nowrap shrink-0"
                >
                  <Download className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>.xlsx</span>
                </button>
                <button
                  type="button"
                  onClick={handleExportPptx}
                  className="inline-flex items-center gap-1 rounded px-2 py-1.5 font-medium text-[#C43E1C] hover:bg-[#FEF2F2] whitespace-nowrap shrink-0"
                >
                  <Download className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>.pptx</span>
                </button>
                <button
                  type="button"
                  onClick={handleExportSlidesHtmlHandout}
                  className="inline-flex items-center gap-1 rounded px-2 py-1.5 font-medium text-[#334155] hover:bg-[#F3F4F6] whitespace-nowrap shrink-0"
                >
                  <FileCode2 className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Слайды .html</span>
                </button>
                <button
                  type="button"
                  onClick={handleExportCsv}
                  className="inline-flex items-center gap-1 rounded px-2 py-1.5 font-medium text-[#334155] hover:bg-[#F3F4F6] whitespace-nowrap shrink-0"
                >
                  <Download className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>.csv</span>
                </button>
                <button
                  type="button"
                  onClick={handleExportWorkspaceBackup}
                  title="Полный перенос Word + Excel + Slides + версий между Windows и Android без Google"
                  className="inline-flex items-center gap-1 rounded px-2 py-1.5 font-semibold text-[#464775] hover:bg-[#EEF2FF] whitespace-nowrap shrink-0"
                >
                  <Save className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Бэкап .omnioffice</span>
                </button>
                <button
                  type="button"
                  onClick={() => window.print()}
                  className="inline-flex items-center gap-1 rounded px-2 py-1.5 font-medium text-[#334155] hover:bg-[#F3F4F6] whitespace-nowrap shrink-0"
                >
                  <Printer className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>PDF</span>
                </button>
                <button
                  type="button"
                  onClick={onSaveAllToOmniOfficeDrive}
                  className="inline-flex items-center gap-1 rounded px-2 py-1.5 font-semibold text-[#185ABD] hover:bg-[#EFF6FF] whitespace-nowrap shrink-0"
                >
                  <CloudUpload className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>{hasDriveToken ? 'В Диск / OmniOffice' : 'Google Диск'}</span>
                </button>
                <button
                  type="button"
                  onClick={handleResetWorkspaceToTemplates}
                  className="ml-auto inline-flex items-center gap-1 rounded px-2 py-1.5 text-[11px] font-medium text-[#64748B] hover:bg-[#FEF2F2] hover:text-[#B91C1C] whitespace-nowrap shrink-0"
                >
                  <RotateCcw className="h-3 w-3" aria-hidden="true" />
                  <span>Сброс</span>
                </button>
              </>
            )}

            {/* === SUB-TAB: ГЛАВНАЯ === */}
            {subTab === 'Главная' && mode === 'word' && (
              <>
                <select
                  value={wordFontFamily}
                  onChange={(e) => setWordFontFamily(e.target.value)}
                  aria-label="Шрифт документа"
                  className="rounded border border-[#CBD5E1] bg-white px-2 py-1 text-xs text-[#1E2430] focus:border-[#185ABD] focus:outline-none"
                >
                  <option value="Manrope, sans-serif">Manrope (Sans)</option>
                  <option value="Georgia, serif">Georgia (Serif)</option>
                  <option value="'JetBrains Mono', monospace">JetBrains Mono</option>
                </select>
                <select
                  value={wordFontSize}
                  onChange={(e) => setWordFontSize(Number(e.target.value))}
                  aria-label="Размер шрифта"
                  className="rounded border border-[#CBD5E1] bg-white px-2 py-1 font-mono text-xs text-[#1E2430] focus:border-[#185ABD] focus:outline-none"
                >
                  {[12, 13, 14, 16, 18, 20].map((sz) => (
                    <option key={sz} value={sz}>
                      {sz} pt
                    </option>
                  ))}
                </select>
                <div className="flex items-center gap-0.5 pr-2 border-r border-[#E2E5EC]">
                  <button
                    type="button"
                    onClick={() => setWordBold((v) => !v)}
                    aria-label="Полужирный"
                    aria-pressed={wordBold}
                    className={`rounded p-1.5 ${wordBold ? 'bg-[#EFF6FF] text-[#185ABD]' : 'text-[#334155] hover:bg-[#F3F4F6]'}`}
                  >
                    <Bold className="h-3.5 w-3.5" />
                  </button>
                  <button
                    type="button"
                    onClick={() => setWordItalic((v) => !v)}
                    aria-label="Курсив"
                    aria-pressed={wordItalic}
                    className={`rounded p-1.5 ${wordItalic ? 'bg-[#EFF6FF] text-[#185ABD]' : 'text-[#334155] hover:bg-[#F3F4F6]'}`}
                  >
                    <Italic className="h-3.5 w-3.5" />
                  </button>
                  <button
                    type="button"
                    onClick={() => setWordUnderline((v) => !v)}
                    aria-label="Подчёркнутый"
                    aria-pressed={wordUnderline}
                    className={`rounded p-1.5 ${wordUnderline ? 'bg-[#EFF6FF] text-[#185ABD]' : 'text-[#334155] hover:bg-[#F3F4F6]'}`}
                  >
                    <Underline className="h-3.5 w-3.5" />
                  </button>
                  <button
                    type="button"
                    onClick={() => setWordStrike((v) => !v)}
                    aria-label="Зачёркнутый"
                    aria-pressed={wordStrike}
                    className={`rounded p-1.5 ${wordStrike ? 'bg-[#EFF6FF] text-[#185ABD]' : 'text-[#334155] hover:bg-[#F3F4F6]'}`}
                  >
                    <Strikethrough className="h-3.5 w-3.5" />
                  </button>
                </div>
                <div className="flex items-center gap-1 pr-2 border-r border-[#E2E5EC]">
                  {(['#1E2430', '#185ABD', '#107C41', '#B91C1C'] as const).map((col) => (
                    <button
                      key={col}
                      type="button"
                      onClick={() => setWordColor(col)}
                      aria-label={`Цвет текста ${col}`}
                      className={`h-5 w-5 rounded-full border ${
                        wordColor === col ? 'ring-2 ring-[#185ABD] ring-offset-1 border-white' : 'border-[#CBD5E1]'
                      }`}
                      style={{ backgroundColor: col }}
                    />
                  ))}
                </div>
                <div className="flex items-center gap-0.5 pr-2 border-r border-[#E2E5EC]">
                  <button
                    type="button"
                    onClick={() => setWordAlign('left')}
                    aria-label="По левому краю"
                    className={`rounded p-1.5 ${wordAlign === 'left' ? 'bg-[#EFF6FF] text-[#185ABD]' : 'text-[#334155] hover:bg-[#F3F4F6]'}`}
                  >
                    <AlignLeft className="h-3.5 w-3.5" />
                  </button>
                  <button
                    type="button"
                    onClick={() => setWordAlign('center')}
                    aria-label="По центру"
                    className={`rounded p-1.5 ${wordAlign === 'center' ? 'bg-[#EFF6FF] text-[#185ABD]' : 'text-[#334155] hover:bg-[#F3F4F6]'}`}
                  >
                    <AlignCenter className="h-3.5 w-3.5" />
                  </button>
                  <button
                    type="button"
                    onClick={() => setWordAlign('right')}
                    aria-label="По правому краю"
                    className={`rounded p-1.5 ${wordAlign === 'right' ? 'bg-[#EFF6FF] text-[#185ABD]' : 'text-[#334155] hover:bg-[#F3F4F6]'}`}
                  >
                    <AlignRight className="h-3.5 w-3.5" />
                  </button>
                </div>
                <button
                  type="button"
                  onClick={() => setShowFindReplace((v) => !v)}
                  aria-pressed={showFindReplace}
                  className={`inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium whitespace-nowrap shrink-0 ${
                    showFindReplace ? 'bg-[#EFF6FF] text-[#185ABD]' : 'text-[#334155] hover:bg-[#F3F4F6]'
                  }`}
                >
                  <Search className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Найти и заменить</span>
                </button>
                <button
                  type="button"
                  onClick={handleExportDocx}
                  className="ml-auto inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#185ABD] hover:bg-[#EFF6FF] whitespace-nowrap shrink-0"
                >
                  <Download className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Экспорт .docx</span>
                </button>
              </>
            )}

            {subTab === 'Главная' && mode === 'excel' && (
              <>
                <div className="flex flex-1 min-w-[200px] items-center gap-1.5">
                  <span className="rounded border border-[#CBD5E1] bg-[#F8FAFC] px-2 py-1 font-mono text-[11px] font-semibold text-[#107C41] w-11 text-center">
                    {selectedCell}
                  </span>
                  <span className="font-mono text-xs font-semibold text-[#64748B]">fx</span>
                  <input
                    type="text"
                    value={grid[selectedCell] ?? ''}
                    disabled={readOnlyMode}
                    onChange={(e) => handleCellChange(selectedCell, e.target.value)}
                    aria-label="Строка формул Excel"
                    placeholder="=SUM(C2:C6), =MEDIAN(...), =COUNTIF(...)"
                    className="flex-1 rounded border border-[#CBD5E1] bg-white px-2.5 py-1 font-mono text-xs text-[#1E2430] focus:border-[#107C41] focus:outline-none disabled:bg-[#F8FAFC]"
                  />
                  <button
                    type="button"
                    onClick={() => handleCellChange(selectedCell, '')}
                    title={`Очистить ячейку ${selectedCell}`}
                    aria-label="Очистить выбранную ячейку"
                    className="rounded p-1.5 text-[#64748B] hover:bg-[#F3F4F6] hover:text-[#B91C1C]"
                  >
                    <Eraser className="h-3.5 w-3.5" />
                  </button>
                </div>
                <div className="flex items-center gap-1 border-l border-[#E2E5EC] pl-2">
                  {(
                    [
                      { id: 'general', label: '123' },
                      { id: 'rub', label: '₽' },
                      { id: 'percent', label: '%' },
                    ] as const
                  ).map((fmt) => (
                    <button
                      key={fmt.id}
                      type="button"
                      onClick={() => setExcelNumberFormat(fmt.id)}
                      className={`rounded px-2 py-1 font-mono text-[11px] font-medium ${
                        excelNumberFormat === fmt.id
                          ? 'bg-[#ECFDF5] text-[#107C41] font-semibold'
                          : 'text-[#525C6E] hover:bg-[#F3F4F6]'
                      }`}
                    >
                      {fmt.label}
                    </button>
                  ))}
                </div>
                <button
                  type="button"
                  onClick={() => setExcelRowCount((r) => Math.min(30, r + 1))}
                  className="inline-flex items-center gap-1 rounded px-2 py-1.5 font-medium text-[#334155] hover:bg-[#F3F4F6] whitespace-nowrap shrink-0"
                >
                  <Plus className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Строка</span>
                </button>
                <button
                  type="button"
                  onClick={() => setExcelColCount((c) => Math.min(12, c + 1))}
                  className="inline-flex items-center gap-1 rounded px-2 py-1.5 font-medium text-[#334155] hover:bg-[#F3F4F6] whitespace-nowrap shrink-0"
                >
                  <Plus className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Столбец</span>
                </button>
                <button
                  type="button"
                  onClick={() => setExcelColCount((c) => Math.max(3, c - 1))}
                  aria-label="Убрать последний столбец"
                  title="Убрать последний столбец"
                  className="inline-flex items-center gap-1 rounded px-1.5 py-1.5 font-medium text-[#64748B] hover:bg-[#F3F4F6] whitespace-nowrap shrink-0"
                >
                  <Minus className="h-3.5 w-3.5" />
                </button>
                <button
                  type="button"
                  onClick={handleExportXlsx}
                  className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#107C41] hover:bg-[#ECFDF5] whitespace-nowrap shrink-0"
                >
                  <Download className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>.xlsx</span>
                </button>
              </>
            )}

            {subTab === 'Главная' && mode === 'powerpoint' && (
              <>
                <button
                  type="button"
                  onClick={handleAddSlide}
                  className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#C43E1C] hover:bg-[#FEF2F2] whitespace-nowrap shrink-0"
                >
                  <Plus className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Новый слайд</span>
                </button>
                <button
                  type="button"
                  onClick={handleDuplicateSlide}
                  className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#334155] hover:bg-[#F3F4F6] whitespace-nowrap shrink-0"
                >
                  <Copy className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Дублировать</span>
                </button>
                <button
                  type="button"
                  onClick={() => handleMoveSlide(-1)}
                  disabled={activeSlideIdx === 0}
                  aria-label="Переместить слайд выше"
                  className="rounded p-1.5 text-[#334155] hover:bg-[#F3F4F6] disabled:opacity-40"
                >
                  <ArrowUp className="h-3.5 w-3.5" />
                </button>
                <button
                  type="button"
                  onClick={() => handleMoveSlide(1)}
                  disabled={activeSlideIdx >= slides.length - 1}
                  aria-label="Переместить слайд ниже"
                  className="rounded p-1.5 text-[#334155] hover:bg-[#F3F4F6] disabled:opacity-40"
                >
                  <ArrowDown className="h-3.5 w-3.5" />
                </button>
                <button
                  type="button"
                  onClick={handleDeleteActiveSlide}
                  disabled={slides.length <= 1}
                  className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#334155] hover:bg-[#F3F4F6] disabled:opacity-40 whitespace-nowrap shrink-0"
                >
                  <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Удалить</span>
                </button>
                <button
                  type="button"
                  onClick={handleExportPptx}
                  className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#C43E1C] hover:bg-[#FEF2F2] whitespace-nowrap shrink-0"
                >
                  <Download className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Экспорт .pptx</span>
                </button>
                <button
                  type="button"
                  onClick={() => setIsPresenting(true)}
                  className="ml-auto inline-flex items-center gap-1.5 rounded bg-[#C43E1C] px-3 py-1.5 font-semibold text-white hover:bg-[#A63214] whitespace-nowrap shrink-0"
                >
                  <Play className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Показ слайдов</span>
                </button>
              </>
            )}

            {subTab === 'Главная' && mode === 'omnicore' && (
              <>
                <button
                  type="button"
                  onClick={onDownloadOmniOfficeZip}
                  className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-semibold text-[#185ABD] hover:bg-[#EFF6FF] whitespace-nowrap shrink-0"
                >
                  <FolderArchive className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Скачать пакет OmniOffice.zip (без Google)</span>
                </button>
                <button
                  type="button"
                  onClick={handleExportWorkspaceBackup}
                  className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#464775] hover:bg-[#EEF2FF] whitespace-nowrap shrink-0"
                >
                  <Save className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Бэкап .omnioffice.json</span>
                </button>
                <button
                  type="button"
                  onClick={() => setRightPanel('webdav')}
                  className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#107C41] hover:bg-[#ECFDF5] whitespace-nowrap shrink-0"
                >
                  <Server className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>WebDAV / Nextcloud</span>
                </button>
                <button
                  type="button"
                  onClick={onSaveAllToOmniOfficeDrive}
                  className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#334155] hover:bg-[#F3F4F6] whitespace-nowrap shrink-0"
                >
                  <CloudUpload className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>В Google Диск / OmniOffice</span>
                </button>
              </>
            )}

            {/* === SUB-TAB: ВСТАВКА === */}
            {subTab === 'Вставка' && mode === 'word' && (
              <>
                <button
                  type="button"
                  onClick={() => {
                    const toc = buildWordTocMarkdown(wordText);
                    handleWordChange(`${toc}\n${wordText}`);
                    onNotify('В начало документа вставлено автоматическое оглавление.');
                  }}
                  className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-semibold text-[#185ABD] hover:bg-[#EFF6FF] whitespace-nowrap shrink-0"
                >
                  <ListTree className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Оглавление (TOC)</span>
                </button>
                <button
                  type="button"
                  onClick={() =>
                    handleWordChange(
                      `${wordText}\n\n| Этап | Ответственный | Срок |\n| --- | --- | --- |\n| Сборка Windows | Tauri v2 | 3 дня |\n| Сборка Android | APK без GMS | 3 дня |`
                    )
                  }
                  className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#334155] hover:bg-[#F3F4F6] whitespace-nowrap shrink-0"
                >
                  <TableIcon className="h-3.5 w-3.5 text-[#185ABD]" aria-hidden="true" />
                  <span>Таблица</span>
                </button>
                <button
                  type="button"
                  onClick={() =>
                    handleWordChange(
                      `${wordText}\n\n- [ ] Проверить оффлайн-экспорт .docx/.xlsx/.pptx\n- [ ] Установить сборку на Windows и Android`
                    )
                  }
                  className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#334155] hover:bg-[#F3F4F6] whitespace-nowrap shrink-0"
                >
                  <Check className="h-3.5 w-3.5 text-[#107C41]" aria-hidden="true" />
                  <span>Чек-лист</span>
                </button>
                <button
                  type="button"
                  onClick={() =>
                    handleWordChange(
                      `${wordText}\n\nДата документа: ${new Date().toLocaleDateString('ru-RU')}`
                    )
                  }
                  className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#334155] hover:bg-[#F3F4F6] whitespace-nowrap shrink-0"
                >
                  <span>Дата ({new Date().toLocaleDateString('ru-RU')})</span>
                </button>
                <button
                  type="button"
                  onClick={() =>
                    handleWordChange(
                      `${wordText}\n\nИтого из Excel («${activeSheet.name}»): {{Excel!C7}} дн. (среднее: {{=AVERAGE(C2:C6)}}, медиана: {{=MEDIAN(C2:C6)}})`
                    )
                  }
                  className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-semibold text-[#185ABD] hover:bg-[#EFF6FF] whitespace-nowrap shrink-0"
                >
                  <Link2 className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Живая формула {'{{Excel!C7}}'}</span>
                </button>
              </>
            )}

            {subTab === 'Вставка' && mode === 'excel' && (
              <>
                <span className="text-[11px] font-medium text-[#525C6E]">
                  В {selectedCell}:
                </span>
                {(
                  [
                    { label: '=SUM', val: '=SUM(C2:C6)' },
                    { label: '=AVERAGE', val: '=AVERAGE(C2:C6)' },
                    { label: '=MEDIAN', val: '=MEDIAN(C2:C6)' },
                    { label: '=COUNTIF(>5)', val: '=COUNTIF(C2:C6, ">5")' },
                    { label: '=SUMIF(>5)', val: '=SUMIF(C2:C6, ">5")' },
                    { label: '=ROUND', val: '=ROUND(AVERAGE(C2:C6), 1)' },
                    { label: '=PRODUCT', val: '=PRODUCT(C2:C3)' },
                    { label: '=IF', val: '=IF(C7>25, "Полный цикл", "Быстрый старт")' },
                  ] as const
                ).map((fn) => (
                  <button
                    key={fn.label}
                    type="button"
                    onClick={() => handleCellChange(selectedCell, fn.val)}
                    className="rounded border border-[#CBD5E1] bg-[#F8FAFC] px-2 py-1 font-mono text-[11px] text-[#107C41] hover:bg-[#ECFDF5] whitespace-nowrap shrink-0"
                  >
                    {fn.label}
                  </button>
                ))}
                <div className="h-5 w-px bg-[#E2E5EC]" aria-hidden="true" />
                <button
                  type="button"
                  onClick={() => setShowExcelChart((v) => !v)}
                  aria-pressed={showExcelChart}
                  className={`inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-semibold whitespace-nowrap shrink-0 ${
                    showExcelChart
                      ? 'bg-[#ECFDF5] text-[#107C41]'
                      : 'text-[#334155] hover:bg-[#F3F4F6]'
                  }`}
                >
                  <BarChart3 className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>{showExcelChart ? 'Скрыть диаграмму' : 'Вставить диаграмму'}</span>
                </button>
                <button
                  type="button"
                  onClick={handleAddSheet}
                  className="inline-flex items-center gap-1 rounded px-2 py-1.5 font-medium text-[#334155] hover:bg-[#F3F4F6] whitespace-nowrap shrink-0"
                >
                  <Plus className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Лист</span>
                </button>
              </>
            )}

            {subTab === 'Вставка' && mode === 'powerpoint' && (
              <>
                <button
                  type="button"
                  onClick={() => {
                    const total = evaluateCellValue('C7', grid);
                    const avg = evaluateCellValue('D7', grid);
                    const updated = slides.map((s, i) =>
                      i === activeSlideIdx
                        ? {
                            ...s,
                            body: `${s.body}\n• [Метрика из Excel «${activeSheet.name}»]: Итого = ${total}, Среднее = ${avg}`,
                          }
                        : s
                    );
                    updateSlidesWithHistory(updated);
                    onNotify('Метрика из Excel вставлена в активный слайд.');
                  }}
                  className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-semibold text-[#C43E1C] hover:bg-[#FEF2F2] whitespace-nowrap shrink-0"
                >
                  <BarChart3 className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Вставить метрику из Excel</span>
                </button>
                <button
                  type="button"
                  onClick={() => {
                    const updated = slides.map((s, i) =>
                      i === activeSlideIdx
                        ? {
                            ...s,
                            body: `${s.body}\n• Шаг 1: Проверка локальной сборки\n• Шаг 2: Синхронизация по WebDAV / Drive`,
                          }
                        : s
                    );
                    updateSlidesWithHistory(updated);
                  }}
                  className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#334155] hover:bg-[#F3F4F6] whitespace-nowrap shrink-0"
                >
                  <Plus className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Блок шагов</span>
                </button>
                <button
                  type="button"
                  onClick={() => setShowSlideNotes((v) => !v)}
                  aria-pressed={showSlideNotes}
                  className={`inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium whitespace-nowrap shrink-0 ${
                    showSlideNotes ? 'bg-[#FEF2F2] text-[#C43E1C]' : 'text-[#334155] hover:bg-[#F3F4F6]'
                  }`}
                >
                  <span>{showSlideNotes ? 'Заметки докладчика: Вкл' : 'Заметки докладчика'}</span>
                </button>
              </>
            )}

            {subTab === 'Вставка' && mode === 'omnicore' && (
              <button
                type="button"
                onClick={handleSaveLocalSnapshot}
                className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-semibold text-[#464775] hover:bg-[#EEF2FF] whitespace-nowrap shrink-0"
              >
                <Save className="h-3.5 w-3.5" aria-hidden="true" />
                <span>Создать локальную точку восстановления</span>
              </button>
            )}

            {/* === SUB-TAB: КОНТЕКСТ (Макет / Формулы и Данные / Дизайн и Показ) === */}
            {subTab === 'Контекст' && mode === 'word' && (
              <>
                <span className="text-[11px] text-[#525C6E]">Ориентация:</span>
                <button
                  type="button"
                  onClick={() => setWordOrientation('portrait')}
                  className={`rounded px-2 py-1 font-medium ${
                    wordOrientation === 'portrait'
                      ? 'bg-[#EFF6FF] text-[#185ABD] font-semibold'
                      : 'text-[#334155] hover:bg-[#F3F4F6]'
                  }`}
                >
                  A4
                </button>
                <button
                  type="button"
                  onClick={() => setWordOrientation('landscape')}
                  className={`rounded px-2 py-1 font-medium ${
                    wordOrientation === 'landscape'
                      ? 'bg-[#EFF6FF] text-[#185ABD] font-semibold'
                      : 'text-[#334155] hover:bg-[#F3F4F6]'
                  }`}
                >
                  Альбом
                </button>
                <div className="h-5 w-px bg-[#E2E5EC]" aria-hidden="true" />
                <span className="text-[11px] text-[#525C6E]">Поля:</span>
                {(
                  [
                    { id: 'narrow', label: 'Узкие' },
                    { id: 'normal', label: 'Обычные' },
                    { id: 'wide', label: 'Широкие' },
                  ] as const
                ).map((m) => (
                  <button
                    key={m.id}
                    type="button"
                    onClick={() => setWordMargin(m.id)}
                    className={`rounded px-2 py-1 font-medium ${
                      wordMargin === m.id
                        ? 'bg-[#EFF6FF] text-[#185ABD] font-semibold'
                        : 'text-[#334155] hover:bg-[#F3F4F6]'
                    }`}
                  >
                    {m.label}
                  </button>
                ))}
                <div className="h-5 w-px bg-[#E2E5EC]" aria-hidden="true" />
                <span className="text-[11px] text-[#525C6E]">Интервал:</span>
                {[1.0, 1.15, 1.5, 2.0].map((lh) => (
                  <button
                    key={lh}
                    type="button"
                    onClick={() => setWordLineHeight(lh)}
                    className={`rounded px-1.5 py-1 font-mono text-[11px] ${
                      wordLineHeight === lh
                        ? 'bg-[#EFF6FF] text-[#185ABD] font-semibold'
                        : 'text-[#334155] hover:bg-[#F3F4F6]'
                    }`}
                  >
                    {lh}
                  </button>
                ))}
                <input
                  type="text"
                  value={wordHeaderText}
                  onChange={(e) => setWordHeaderText(e.target.value)}
                  aria-label="Верхний колонтитул документа"
                  placeholder="Колонтитул..."
                  className="ml-auto w-48 rounded border border-[#CBD5E1] px-2 py-1 text-xs text-[#1E2430] focus:border-[#185ABD] focus:outline-none"
                />
              </>
            )}

            {subTab === 'Контекст' && mode === 'excel' && (
              <>
                <button
                  type="button"
                  onClick={() => setShowExcelFormulas((v) => !v)}
                  aria-pressed={showExcelFormulas}
                  className={`inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium whitespace-nowrap shrink-0 ${
                    showExcelFormulas
                      ? 'bg-[#ECFDF5] text-[#107C41] font-semibold'
                      : 'text-[#334155] hover:bg-[#F3F4F6]'
                  }`}
                >
                  <span>{showExcelFormulas ? 'Режим: Формулы (fx)' : 'Показать формулы'}</span>
                </button>
                <button
                  type="button"
                  onClick={() => setConditionalFormatting((v) => !v)}
                  aria-pressed={conditionalFormatting}
                  className={`inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium whitespace-nowrap shrink-0 ${
                    conditionalFormatting
                      ? 'bg-[#ECFDF5] text-[#107C41] font-semibold'
                      : 'text-[#334155] hover:bg-[#F3F4F6]'
                  }`}
                >
                  <span>Условное форматирование</span>
                </button>
                <button
                  type="button"
                  onClick={() => {
                    handleCellChange(selectedCell, '=SUM(C2:C6)');
                    onNotify(`В ячейку ${selectedCell} вставлена формула =SUM(C2:C6).`);
                  }}
                  className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-semibold text-[#107C41] hover:bg-[#ECFDF5] whitespace-nowrap shrink-0"
                >
                  <span>Σ Автосумма</span>
                </button>
                <button
                  type="button"
                  onClick={() =>
                    handleRunMacro(
                      'excel-sort-col-c-desc',
                      'excel',
                      'Сортировка строк 2–6 по столбцу C'
                    )
                  }
                  className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#334155] hover:bg-[#F3F4F6] whitespace-nowrap shrink-0"
                >
                  <span>Сортировка C ↓</span>
                </button>
                <div className="flex items-center gap-1.5 ml-auto">
                  <Filter className="h-3.5 w-3.5 text-[#64748B]" aria-hidden="true" />
                  <input
                    type="search"
                    value={excelFilterQuery}
                    onChange={(e) => setExcelFilterQuery(e.target.value)}
                    placeholder="Фильтр строк..."
                    aria-label="Фильтр строк Excel"
                    className="w-40 rounded border border-[#CBD5E1] px-2.5 py-1 text-xs focus:border-[#107C41] focus:outline-none"
                  />
                </div>
              </>
            )}

            {subTab === 'Контекст' && mode === 'powerpoint' && (
              <>
                <span className="text-[11px] text-[#525C6E]">Макет:</span>
                {(
                  [
                    { id: 'title', label: 'Титульный' },
                    { id: 'bullets', label: 'Тезисы' },
                    { id: 'two-col', label: '2 колонки' },
                    { id: 'metrics', label: 'Карточки' },
                  ] as const
                ).map((lay) => (
                  <button
                    key={lay.id}
                    type="button"
                    onClick={() => handleChangeSlideLayout(lay.id)}
                    className={`rounded px-2 py-1 font-medium ${
                      activeSlideLayout === lay.id
                        ? 'bg-[#FEF2F2] text-[#C43E1C] font-semibold'
                        : 'text-[#525C6E] hover:bg-[#F3F4F6]'
                    }`}
                  >
                    {lay.label}
                  </button>
                ))}
                <div className="h-5 w-px bg-[#E2E5EC]" aria-hidden="true" />
                <span className="text-[11px] text-[#525C6E]">Тема:</span>
                {(
                  [
                    { id: 'cobalt', label: 'Светлая' },
                    { id: 'warm', label: 'Бумага' },
                    { id: 'slate', label: 'Тёмная' },
                  ] as const
                ).map((t) => (
                  <button
                    key={t.id}
                    type="button"
                    onClick={() => setSlideTheme(t.id)}
                    className={`rounded px-2 py-1 font-medium ${
                      slideTheme === t.id
                        ? 'bg-[#FEF2F2] text-[#C43E1C] font-semibold'
                        : 'text-[#525C6E] hover:bg-[#F3F4F6]'
                    }`}
                  >
                    {t.label}
                  </button>
                ))}
                <div className="h-5 w-px bg-[#E2E5EC]" aria-hidden="true" />
                {(['16:9', '4:3'] as const).map((ratio) => (
                  <button
                    key={ratio}
                    type="button"
                    onClick={() => setSlideAspect(ratio)}
                    className={`rounded px-2 py-1 font-mono text-[11px] ${
                      slideAspect === ratio
                        ? 'bg-[#FEF2F2] text-[#C43E1C] font-semibold'
                        : 'text-[#525C6E] hover:bg-[#F3F4F6]'
                    }`}
                  >
                    {ratio}
                  </button>
                ))}
                <button
                  type="button"
                  onClick={() => {
                    setActiveSlideIdx(0);
                    setIsPresenting(true);
                  }}
                  className="ml-auto inline-flex items-center gap-1.5 rounded bg-[#C43E1C] px-3 py-1.5 font-semibold text-white hover:bg-[#A63214] whitespace-nowrap shrink-0"
                >
                  <Play className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>С 1-го слайда</span>
                </button>
              </>
            )}

            {subTab === 'Контекст' && mode === 'omnicore' && (
              <span className="text-[#525C6E]">
                Сборка Windows + Android настроена в <code className="font-mono">/OmniOffice/tauri.conf.json</code> (minSdk 24, 0% GMS) и <code className="font-mono">/OmniOffice/AUDIT_AND_22_FEATURES.md</code>.
              </span>
            )}

            {/* === SUB-TAB: РЕЦЕНЗИРОВАНИЕ === */}
            {subTab === 'Рецензирование' && (
              <>
                <button
                  type="button"
                  onClick={() =>
                    setRightPanel((cur) => (cur === 'comments' ? 'none' : 'comments'))
                  }
                  aria-pressed={rightPanel === 'comments'}
                  className={`inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-semibold whitespace-nowrap shrink-0 ${
                    rightPanel === 'comments'
                      ? 'bg-[#EFF6FF] text-[#185ABD]'
                      : 'text-[#334155] hover:bg-[#F3F4F6]'
                  }`}
                >
                  <MessageSquare className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Комментарии ({openCommentsCount})</span>
                </button>
                {mode === 'word' && (
                  <button
                    type="button"
                    onClick={() => setShowTrackChanges((v) => !v)}
                    aria-pressed={showTrackChanges}
                    className={`inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-semibold whitespace-nowrap shrink-0 ${
                      showTrackChanges
                        ? 'bg-[#EFF6FF] text-[#185ABD]'
                        : 'text-[#334155] hover:bg-[#F3F4F6]'
                    }`}
                  >
                    <GitCompare className="h-3.5 w-3.5" aria-hidden="true" />
                    <span>Режим исправлений (Track Changes)</span>
                  </button>
                )}
                <button
                  type="button"
                  onClick={() =>
                    setRightPanel((cur) => (cur === 'snapshots' ? 'none' : 'snapshots'))
                  }
                  aria-pressed={rightPanel === 'snapshots'}
                  className={`inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-semibold whitespace-nowrap shrink-0 ${
                    rightPanel === 'snapshots'
                      ? 'bg-[#EFF6FF] text-[#185ABD]'
                      : 'text-[#334155] hover:bg-[#F3F4F6]'
                  }`}
                >
                  <History className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Версии и Diff ({docSnapshots.length})</span>
                </button>
                <button
                  type="button"
                  onClick={handleSaveLocalSnapshot}
                  className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#107C41] hover:bg-[#ECFDF5] whitespace-nowrap shrink-0"
                >
                  <Save className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Зафиксировать</span>
                </button>
                <span className="ml-auto font-mono text-[11px] tabular-nums text-[#525C6E]">
                  {docStats}
                </span>
              </>
            )}

            {/* === SUB-TAB: ВИД === */}
            {subTab === 'Вид' && (
              <>
                <span className="text-[11px] text-[#525C6E]">Масштаб:</span>
                {[85, 100, 115, 130].map((z) => (
                  <button
                    key={z}
                    type="button"
                    onClick={() => setCanvasZoom(z)}
                    className={`rounded px-2 py-1 font-mono text-[11px] tabular-nums ${
                      canvasZoom === z
                        ? 'bg-[#EFF6FF] text-[#185ABD] font-semibold'
                        : 'text-[#525C6E] hover:bg-[#F3F4F6]'
                    }`}
                  >
                    {z}%
                  </button>
                ))}
                <div className="h-5 w-px bg-[#E2E5EC]" aria-hidden="true" />
                <button
                  type="button"
                  onClick={() => setReadOnlyMode((v) => !v)}
                  aria-pressed={readOnlyMode}
                  className={`inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium whitespace-nowrap shrink-0 ${
                    readOnlyMode
                      ? 'bg-[#EFF6FF] text-[#185ABD] font-semibold'
                      : 'text-[#334155] hover:bg-[#F3F4F6]'
                  }`}
                >
                  {readOnlyMode ? (
                    <BookOpen className="h-3.5 w-3.5" aria-hidden="true" />
                  ) : (
                    <Eye className="h-3.5 w-3.5" aria-hidden="true" />
                  )}
                  <span>{readOnlyMode ? 'Режим чтения' : 'Режим правки'}</span>
                </button>
                {mode === 'word' && (
                  <>
                    <button
                      type="button"
                      onClick={() => setShowWordOutline((v) => !v)}
                      aria-pressed={showWordOutline}
                      className={`inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium whitespace-nowrap shrink-0 ${
                        showWordOutline
                          ? 'bg-[#EFF6FF] text-[#185ABD] font-semibold'
                          : 'text-[#334155] hover:bg-[#F3F4F6]'
                      }`}
                    >
                      <ListTree className="h-3.5 w-3.5" aria-hidden="true" />
                      <span>Навигация ({wordHeadings.length})</span>
                    </button>
                    <button
                      type="button"
                      onClick={() => setShowRuler((v) => !v)}
                      aria-pressed={showRuler}
                      className={`rounded px-2.5 py-1.5 font-medium whitespace-nowrap shrink-0 ${
                        showRuler ? 'bg-[#EFF6FF] text-[#185ABD]' : 'text-[#334155] hover:bg-[#F3F4F6]'
                      }`}
                    >
                      Линейка
                    </button>
                  </>
                )}
                {mode === 'excel' && (
                  <>
                    <button
                      type="button"
                      onClick={() => setShowExcelGridlines((v) => !v)}
                      aria-pressed={showExcelGridlines}
                      className={`inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium whitespace-nowrap shrink-0 ${
                        showExcelGridlines
                          ? 'bg-[#ECFDF5] text-[#107C41]'
                          : 'text-[#334155] hover:bg-[#F3F4F6]'
                      }`}
                    >
                      <Grid className="h-3.5 w-3.5" aria-hidden="true" />
                      <span>Сетка</span>
                    </button>
                    <button
                      type="button"
                      onClick={() => setFreezeExcelHeader((v) => !v)}
                      aria-pressed={freezeExcelHeader}
                      className={`rounded px-2.5 py-1.5 font-medium whitespace-nowrap shrink-0 ${
                        freezeExcelHeader
                          ? 'bg-[#ECFDF5] text-[#107C41] font-semibold'
                          : 'text-[#334155] hover:bg-[#F3F4F6]'
                      }`}
                    >
                      Закрепить шапку
                    </button>
                  </>
                )}
                <button
                  type="button"
                  onClick={() => setFocusMode(true)}
                  className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#334155] hover:bg-[#F3F4F6] whitespace-nowrap shrink-0"
                >
                  <Maximize2 className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Фокус-режим</span>
                </button>
                <button
                  type="button"
                  onClick={() => setShortcutsOpen(true)}
                  className="ml-auto inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#185ABD] hover:bg-[#EFF6FF] whitespace-nowrap shrink-0"
                >
                  <Keyboard className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Горячие клавиши</span>
                </button>
              </>
            )}

            {/* === SUB-TAB: ОМНИКОР (8 Макросов + WebDAV без Google + Палитра) === */}
            {subTab === 'Омникор' && (
              <>
                <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-[#464775]">
                  <Sparkles className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Макросы (8):</span>
                </span>
                {BUILTIN_MACROS.map((macro) => (
                  <button
                    key={macro.id}
                    type="button"
                    onClick={() => handleRunMacro(macro.id, macro.target, macro.name)}
                    title={macro.description}
                    className="rounded border border-[#CBD5E1] bg-[#F8FAFC] px-2 py-1 text-[11px] font-medium text-[#1E2430] hover:border-[#464775] hover:bg-[#EEF2FF] whitespace-nowrap shrink-0"
                  >
                    {macro.target === 'word' ? 'W:' : 'X:'} {macro.name}
                  </button>
                ))}
                <div className="h-5 w-px bg-[#E2E5EC]" aria-hidden="true" />
                <button
                  type="button"
                  onClick={() =>
                    setRightPanel((cur) => (cur === 'webdav' ? 'none' : 'webdav'))
                  }
                  aria-pressed={rightPanel === 'webdav'}
                  className={`inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-semibold whitespace-nowrap shrink-0 ${
                    rightPanel === 'webdav'
                      ? 'bg-[#ECFDF5] text-[#107C41]'
                      : 'text-[#107C41] hover:bg-[#ECFDF5]'
                  }`}
                >
                  <Server className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>WebDAV</span>
                </button>
                <button
                  type="button"
                  onClick={onOpenCommandPalette}
                  className="inline-flex items-center gap-1 rounded px-2 py-1.5 font-medium text-[#334155] hover:bg-[#F3F4F6] whitespace-nowrap shrink-0"
                >
                  <Terminal className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Ctrl+K</span>
                </button>
              </>
            )}
          </div>
        )}

        {/* Word Find & Replace Bar */}
        {showFindReplace && mode === 'word' && !focusMode && (
          <div className="flex flex-wrap items-center gap-2 border-b border-[#E2E5EC] bg-[#F8FAFC] px-4 py-2 text-xs">
            <input
              type="text"
              value={findQuery}
              onChange={(e) => setFindQuery(e.target.value)}
              placeholder="Найти текст..."
              aria-label="Найти в документе"
              className="w-44 rounded border border-[#CBD5E1] bg-white px-2.5 py-1 text-xs focus:border-[#185ABD] focus:outline-none"
            />
            <input
              type="text"
              value={replaceQuery}
              onChange={(e) => setReplaceQuery(e.target.value)}
              placeholder="Заменить на..."
              aria-label="Заменить на"
              className="w-44 rounded border border-[#CBD5E1] bg-white px-2.5 py-1 text-xs focus:border-[#185ABD] focus:outline-none"
            />
            <button
              type="button"
              onClick={handleReplaceAllWord}
              className="rounded bg-[#185ABD] px-3 py-1 font-semibold text-white hover:bg-[#144A9C]"
            >
              Заменить все
            </button>
            <button
              type="button"
              onClick={() => setShowFindReplace(false)}
              aria-label="Закрыть поиск"
              className="ml-auto rounded p-1 text-[#64748B] hover:bg-[#E2E8F0]"
            >
              <X className="h-3.5 w-3.5" />
            </button>
          </div>
        )}

        {/* Main Document Canvas + Optional Side Drawer */}
        <div
          className={`grid bg-[#F3F4F6] min-h-[460px] ${
            splitView && devicePreview === 'windows' && !focusMode
              ? 'grid-cols-1 lg:grid-cols-2 divide-y lg:divide-y-0 lg:divide-x divide-[#D8DDE6]'
              : rightPanel !== 'none' && devicePreview === 'windows' && !focusMode
                ? 'grid-cols-1 lg:grid-cols-12 divide-y lg:divide-y-0 lg:divide-x divide-[#D8DDE6]'
                : 'grid-cols-1'
          }`}
        >
          {/* Primary Active Document Surface */}
          <div
            className={`p-4 sm:p-6 overflow-x-auto ${
              rightPanel !== 'none' && !splitView && devicePreview === 'windows' && !focusMode
                ? 'lg:col-span-8'
                : ''
            }`}
          >
            {/* === WORD SURFACE === */}
            {mode === 'word' && (
              <div
                className={
                  showWordOutline && devicePreview === 'windows' && !focusMode
                    ? 'grid grid-cols-12 gap-4 items-start'
                    : ''
                }
              >
                {/* Interactive Outline Navigation Pane */}
                {showWordOutline && devicePreview === 'windows' && !focusMode && (
                  <aside className="col-span-3 rounded border border-[#D8DDE6] bg-white p-3.5 space-y-2 text-xs">
                    <div className="flex items-center justify-between border-b border-[#E2E5EC] pb-2">
                      <span className="font-semibold text-[#1E2430]">Навигация</span>
                      <button
                        type="button"
                        onClick={() => setShowWordOutline(false)}
                        aria-label="Скрыть навигацию"
                        className="rounded p-0.5 text-[#64748B] hover:bg-[#F3F4F6]"
                      >
                        <X className="h-3 w-3" />
                      </button>
                    </div>
                    {wordHeadings.length === 0 ? (
                      <p className="text-[11px] text-[#64748B]">
                        Используйте # или ## для создания заголовков.
                      </p>
                    ) : (
                      <ul className="space-y-1">
                        {wordHeadings.map((h, idx) => (
                          <li key={`${h.lineIndex}-${idx}`}>
                            <button
                              type="button"
                              onClick={() => {
                                const el = wordEditorRef.current;
                                if (!el) return;
                                const pos = wordText.indexOf(h.text);
                                el.focus();
                                if (pos >= 0) el.setSelectionRange(pos, pos + h.text.length);
                              }}
                              className={`w-full truncate rounded px-2 py-1 text-left hover:bg-[#EFF6FF] hover:text-[#185ABD] ${
                                h.level === 1
                                  ? 'font-semibold text-[#1E2430]'
                                  : h.level === 2
                                    ? 'pl-4 text-[#334155]'
                                    : 'pl-6 text-[11px] text-[#64748B]'
                              }`}
                            >
                              {h.text}
                            </button>
                          </li>
                        ))}
                      </ul>
                    )}
                  </aside>
                )}

                <div
                  className={
                    showWordOutline && devicePreview === 'windows' && !focusMode ? 'col-span-9' : ''
                  }
                >
                  <div
                    className={`mx-auto rounded border border-[#D8DDE6] bg-white shadow-xs transition-all ${
                      wordOrientation === 'landscape' ? 'max-w-4xl' : 'max-w-2xl'
                    } ${wordPaddingClass}`}
                    style={{ fontSize: `${Math.round((wordFontSize * canvasZoom) / 100)}px` }}
                  >
                    {showRuler && (
                      <div
                        aria-hidden="true"
                        className="mb-3 flex items-center justify-between border-b border-[#E2E5EC] pb-1 font-mono text-[10px] text-[#94A3B8] select-none"
                      >
                        <span>0</span>
                        <span>· 2 ·</span>
                        <span>· 4 ·</span>
                        <span>· 6 ·</span>
                        <span>· 8 ·</span>
                        <span>· 10 ·</span>
                        <span>· 12 ·</span>
                        <span>{wordOrientation === 'landscape' ? '26 см' : '18 см'}</span>
                      </div>
                    )}
                    {wordHeaderText && (
                      <div className="mb-3 border-b border-dashed border-[#E2E5EC] pb-1.5 text-[11px] text-[#64748B]">
                        {wordHeaderText}
                      </div>
                    )}
                    {readOnlyMode ? (
                      <div
                        className={`whitespace-pre-wrap ${
                          wordBold ? 'font-bold' : 'font-normal'
                        } ${wordItalic ? 'italic' : ''} ${wordUnderline ? 'underline' : ''} ${
                          wordStrike ? 'line-through' : ''
                        }`}
                        style={{
                          textAlign: wordAlign,
                          color: wordColor,
                          fontFamily: wordFontFamily,
                          lineHeight: wordLineHeight,
                        }}
                      >
                        {resolvedWordPreview}
                      </div>
                    ) : (
                      <>
                        <textarea
                          ref={wordEditorRef}
                          value={wordText}
                          onChange={(e) => handleWordChange(e.target.value)}
                          rows={15}
                          aria-label="Редактор документа OmniWord"
                          className={`w-full resize-y border-0 bg-transparent focus:outline-none ${
                            wordBold ? 'font-bold' : 'font-normal'
                          } ${wordItalic ? 'italic' : ''} ${wordUnderline ? 'underline' : ''} ${
                            wordStrike ? 'line-through' : ''
                          }`}
                          style={{
                            textAlign: wordAlign,
                            color: wordColor,
                            fontFamily: wordFontFamily,
                            lineHeight: wordLineHeight,
                          }}
                        />
                        {hasLiveWordFormulas && (
                          <div className="mt-3 rounded border border-[#BFDBFE] bg-[#EFF6FF] px-3 py-2 text-xs text-[#1E3A8A]">
                            <div className="font-semibold mb-1">
                              Живой пересчёт формул Excel внутри документа:
                            </div>
                            <div className="whitespace-pre-wrap font-mono text-[11px] leading-relaxed">
                              {resolvedWordPreview
                                .split('\n')
                                .filter((_, idx) =>
                                  /\{\{/.test(wordText.split('\n')[idx] || '')
                                )
                                .join('\n')}
                            </div>
                          </div>
                        )}
                        {showTrackChanges && (
                          <div className="mt-4 rounded border border-[#CBD5E1] bg-[#F8FAFC] p-3 text-xs space-y-2">
                            <div className="flex items-center justify-between">
                              <span className="font-semibold text-[#1E2430]">
                                Режим исправлений (Track Changes vs начало сессии)
                              </span>
                              <span className="font-mono text-[11px] tabular-nums">
                                <span className="text-[#107C41]">+{trackChangesSummary.added}</span>{' '}
                                <span className="text-[#B91C1C]">-{trackChangesSummary.removed}</span>
                              </span>
                            </div>
                            <div className="max-h-40 overflow-y-auto font-mono text-[11px] space-y-0.5">
                              {trackChangesDiff.map((ln, idx) => (
                                <div
                                  key={idx}
                                  className={
                                    ln.type === 'added'
                                      ? 'bg-[#DCFCE7] text-[#14532D] px-1'
                                      : ln.type === 'removed'
                                        ? 'bg-[#FEE2E2] text-[#7F1D1D] px-1 line-through'
                                        : 'text-[#64748B] px-1'
                                  }
                                >
                                  {ln.type === 'added' ? '+ ' : ln.type === 'removed' ? '- ' : '  '}
                                  {ln.text || ' '}
                                </div>
                              ))}
                            </div>
                          </div>
                        )}
                      </>
                    )}
                  </div>
                </div>
              </div>
            )}

            {/* === EXCEL SURFACE === */}
            {mode === 'excel' && (
              <div className="space-y-4">
                <div className="rounded border border-[#CBD5E1] bg-white overflow-hidden">
                  <div className={freezeExcelHeader ? 'max-h-[430px] overflow-auto' : 'overflow-x-auto'}>
                    <table className="w-full border-collapse text-left text-xs">
                      <thead className={freezeExcelHeader ? 'sticky top-0 z-10' : ''}>
                        <tr className="bg-[#F8FAFC] text-[#525C6E] border-b border-[#CBD5E1]">
                          <th className="w-9 border-r border-[#E2E5EC] py-2 text-center font-mono bg-[#F8FAFC]">
                            #
                          </th>
                          {Array.from({ length: excelColCount }).map((_, cIdx) => (
                            <th
                              key={cIdx}
                              className={`border-r last:border-r-0 border-[#E2E5EC] px-2.5 py-2 font-mono text-center bg-[#F8FAFC] ${
                                cIdx === 0
                                  ? 'min-w-[195px]'
                                  : cIdx === 1
                                    ? 'min-w-[175px]'
                                    : cIdx === 2
                                      ? 'min-w-[78px]'
                                      : 'min-w-[110px]'
                              }`}
                            >
                              {colIndexToLetter(cIdx)}
                            </th>
                          ))}
                        </tr>
                      </thead>
                      <tbody className={showExcelGridlines ? 'divide-y divide-[#E2E5EC]' : ''}>
                        {Array.from({ length: excelRowCount }).map((_, rIdx) => {
                          const rowNum = rIdx + 1;
                          if (excelFilterQuery.trim() && rowNum > 1) {
                            const rowText = Array.from({ length: excelColCount })
                              .map((__, cIdx) => grid[`${colIndexToLetter(cIdx)}${rowNum}`] || '')
                              .join(' ')
                              .toLowerCase();
                            if (!rowText.includes(excelFilterQuery.trim().toLowerCase())) {
                              return null;
                            }
                          }
                          const isHeaderRow = rowNum === 1;
                          const isTotalRow = /итого/i.test(grid[`A${rowNum}`] || '');
                          return (
                            <tr
                              key={rowNum}
                              className={
                                isHeaderRow
                                  ? `bg-[#F8FAFC] font-semibold ${freezeExcelHeader ? 'sticky top-[33px] z-10' : ''}`
                                  : isTotalRow
                                    ? 'bg-[#ECFDF5]/60 font-semibold'
                                    : 'hover:bg-[#FAFBFC]'
                              }
                            >
                              <td className="border-r border-[#E2E5EC] bg-[#F8FAFC] py-1.5 text-center font-mono text-[11px] tabular-nums text-[#64748B]">
                                {rowNum}
                              </td>
                              {Array.from({ length: excelColCount }).map((__, cIdx) => {
                                const ref = `${colIndexToLetter(cIdx)}${rowNum}`;
                                const isSelected = selectedCell === ref;
                                const raw = grid[ref] ?? '';
                                const computed = evaluateCellValue(ref, grid);
                                const numVal = Number(computed);
                                const isNumeric = computed !== '' && Number.isFinite(numVal);
                                const displayVal = showExcelFormulas
                                  ? raw
                                  : isSelected && !readOnlyMode
                                    ? raw
                                    : formatExcelDisplayValue(computed, excelNumberFormat);

                                let condBg = '';
                                if (
                                  conditionalFormatting &&
                                  isNumeric &&
                                  !isHeaderRow &&
                                  !isTotalRow &&
                                  numericRangeBounds
                                ) {
                                  if (numVal >= numericRangeBounds.max) {
                                    condBg = 'bg-[#DCFCE7]/70';
                                  } else if (numVal <= numericRangeBounds.min) {
                                    condBg = 'bg-[#FEF3C7]/75';
                                  }
                                }

                                return (
                                  <td
                                    key={ref}
                                    onClick={() => setSelectedCell(ref)}
                                    className={`${
                                      showExcelGridlines ? 'border-r last:border-r-0 border-[#E2E5EC]' : ''
                                    } p-0 cursor-cell ${condBg} ${
                                      isSelected ? 'ring-2 ring-inset ring-[#107C41] bg-[#ECFDF5]/35' : ''
                                    }`}
                                  >
                                    <input
                                      type="text"
                                      data-cell-ref={ref}
                                      readOnly={readOnlyMode}
                                      value={displayVal}
                                      onFocus={() => setSelectedCell(ref)}
                                      onChange={(e) => handleCellChange(ref, e.target.value)}
                                      onKeyDown={(e) => handleExcelCellKeyDown(e, rowNum, cIdx)}
                                      onPaste={(e) => handleExcelCellPaste(e, rowNum, cIdx)}
                                      aria-label={`Ячейка ${ref}`}
                                      className={`w-full bg-transparent px-2.5 py-2 text-xs focus:outline-none ${
                                        isNumeric && !showExcelFormulas
                                          ? 'text-right font-mono tabular-nums text-[#1E2430]'
                                          : 'text-left text-[#1E2430]'
                                      } ${raw.startsWith('=') && !isSelected ? 'text-[#107C41]' : ''}`}
                                    />
                                  </td>
                                );
                              })}
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  </div>

                  {/* Authentic Bottom Excel Sheet Tabs with Inline Sheet Renaming */}
                  <div className="flex items-center gap-1 border-t border-[#CBD5E1] bg-[#F8FAFC] px-2 py-1.5 text-xs overflow-x-auto">
                    {sheets.map((sh) => {
                      const active = sh.id === activeSheet.id;
                      if (renamingSheetId === sh.id) {
                        return (
                          <input
                            key={sh.id}
                            type="text"
                            autoFocus
                            value={renameSheetDraft}
                            onChange={(e) => setRenameSheetDraft(e.target.value)}
                            onBlur={handleCommitSheetRename}
                            onKeyDown={(e) => {
                              if (e.key === 'Enter') handleCommitSheetRename();
                              if (e.key === 'Escape') setRenamingSheetId(null);
                            }}
                            aria-label="Новое имя листа Excel"
                            className="w-32 rounded border border-[#107C41] bg-white px-2 py-0.5 text-xs font-semibold text-[#1E2430] focus:outline-none"
                          />
                        );
                      }
                      return (
                        <div key={sh.id} className="inline-flex items-center">
                          <button
                            type="button"
                            onClick={() => setActiveSheetId(sh.id)}
                            onDoubleClick={() => {
                              setRenamingSheetId(sh.id);
                              setRenameSheetDraft(sh.name);
                            }}
                            className={`rounded px-3 py-1 font-medium whitespace-nowrap shrink-0 transition-colors ${
                              active
                                ? 'bg-white text-[#107C41] font-semibold border border-[#CBD5E1] shadow-xs'
                                : 'text-[#525C6E] hover:bg-[#E2E8F0]'
                            }`}
                          >
                            {sh.name}
                          </button>
                          {active && (
                            <button
                              type="button"
                              onClick={() => {
                                setRenamingSheetId(sh.id);
                                setRenameSheetDraft(sh.name);
                              }}
                              aria-label="Переименовать текущий лист"
                              title="Переименовать лист"
                              className="ml-0.5 rounded p-1 text-[#64748B] hover:bg-[#E2E8F0] hover:text-[#107C41]"
                            >
                              <Pencil className="h-3 w-3" />
                            </button>
                          )}
                        </div>
                      );
                    })}
                    <button
                      type="button"
                      onClick={handleAddSheet}
                      aria-label="Добавить лист Excel"
                      className="inline-flex items-center gap-1 rounded px-2 py-1 text-[#525C6E] hover:bg-[#E2E8F0] hover:text-[#107C41] whitespace-nowrap shrink-0"
                    >
                      <Plus className="h-3.5 w-3.5" />
                      <span>Лист</span>
                    </button>
                    {sheets.length > 1 && (
                      <button
                        type="button"
                        onClick={handleDeleteActiveSheet}
                        aria-label="Удалить текущий лист"
                        className="ml-auto inline-flex items-center gap-1 rounded px-2 py-1 text-[11px] text-[#64748B] hover:bg-[#FEF2F2] hover:text-[#B91C1C] whitespace-nowrap shrink-0"
                      >
                        <Trash2 className="h-3 w-3" />
                        <span>Удалить лист</span>
                      </button>
                    )}
                  </div>
                </div>

                {/* Live 3-Mode SVG Chart (Bar / Line / Donut) */}
                {showExcelChart && (
                  <ExcelLiveChartCard
                    sheetName={activeSheet.name}
                    data={excelChartBars}
                    chartType={excelChartType}
                    onChangeChartType={setExcelChartType}
                    formatValue={(val) => formatExcelDisplayValue(val, excelNumberFormat)}
                    onClose={() => setShowExcelChart(false)}
                  />
                )}
              </div>
            )}

            {/* === POWERPOINT SURFACE === */}
            {mode === 'powerpoint' && (
              <div
                className={
                  devicePreview === 'android'
                    ? 'flex flex-col gap-3'
                    : 'grid grid-cols-1 gap-4 md:grid-cols-12'
                }
              >
                <div
                  className={
                    devicePreview === 'android'
                      ? 'flex items-stretch gap-2 overflow-x-auto pb-1'
                      : 'md:col-span-3 space-y-2'
                  }
                >
                  {slides.map((sl, idx) => (
                    <button
                      key={sl.id}
                      type="button"
                      onClick={() => setActiveSlideIdx(idx)}
                      className={`rounded border bg-white p-2.5 text-left transition-colors ${
                        devicePreview === 'android' ? 'w-36 shrink-0' : 'w-full'
                      } ${
                        idx === activeSlideIdx
                          ? 'border-[#C43E1C] ring-1 ring-[#C43E1C]/20'
                          : 'border-[#D8DDE6] hover:border-[#94A3B8]'
                      }`}
                    >
                      <div className="font-mono text-[10px] tabular-nums text-[#64748B]">
                        Слайд {idx + 1}
                      </div>
                      <div className="mt-1 line-clamp-2 text-[11px] font-semibold text-[#1E2430]">
                        {sl.title}
                      </div>
                    </button>
                  ))}
                </div>
                <div className={devicePreview === 'android' ? 'space-y-3' : 'md:col-span-9 space-y-3'}>
                  <div
                    className={`${
                      devicePreview === 'android'
                        ? 'p-5 min-h-[260px]'
                        : slideAspect === '4:3'
                          ? 'max-w-xl mx-auto p-7 sm:p-9 min-h-[340px]'
                          : 'p-7 sm:p-10 min-h-[320px]'
                    } rounded border border-[#D8DDE6] shadow-xs flex flex-col ${
                      activeSlideLayout === 'title' ? 'justify-center text-center' : 'justify-center'
                    } space-y-3 ${slideThemeClass}`}
                  >
                    <textarea
                      rows={2}
                      readOnly={readOnlyMode}
                      value={activeSlide.title}
                      onChange={(e) => {
                        const updated = slides.map((s, i) =>
                          i === activeSlideIdx ? { ...s, title: e.target.value } : s
                        );
                        updateSlidesWithHistory(updated);
                      }}
                      aria-label="Заголовок слайда"
                      className={`w-full resize-none bg-transparent font-display font-bold leading-snug focus:outline-none ${
                        activeSlideLayout === 'title' ? 'text-center text-2xl sm:text-3xl' : devicePreview === 'android' ? 'text-lg' : 'text-xl sm:text-2xl'
                      }`}
                    />
                    <input
                      type="text"
                      readOnly={readOnlyMode}
                      value={activeSlide.subtitle}
                      onChange={(e) => {
                        const updated = slides.map((s, i) =>
                          i === activeSlideIdx ? { ...s, subtitle: e.target.value } : s
                        );
                        updateSlidesWithHistory(updated);
                      }}
                      aria-label="Подзаголовок слайда"
                      className={`w-full bg-transparent text-xs opacity-75 focus:outline-none ${
                        activeSlideLayout === 'title' ? 'text-center' : ''
                      }`}
                    />
                    {activeSlideLayout === 'metrics' ? (
                      <div className="grid grid-cols-1 sm:grid-cols-3 gap-3 pt-2">
                        {activeSlide.body
                          .split('\n')
                          .filter((l) => l.trim().length > 0)
                          .slice(0, 3)
                          .map((item, i) => (
                            <div
                              key={i}
                              className="rounded border border-current/15 bg-current/[0.04] p-3 text-xs leading-relaxed"
                            >
                              {item.replace(/^[•\-]\s*/, '')}
                            </div>
                          ))}
                      </div>
                    ) : (
                      <textarea
                        value={activeSlide.body}
                        readOnly={readOnlyMode}
                        onChange={(e) => {
                          const updated = slides.map((s, i) =>
                            i === activeSlideIdx ? { ...s, body: e.target.value } : s
                          );
                          updateSlidesWithHistory(updated);
                        }}
                        rows={6}
                        aria-label="Содержимое слайда"
                        className={`w-full resize-none bg-transparent text-sm leading-relaxed opacity-90 focus:outline-none ${
                          activeSlideLayout === 'two-col' ? 'sm:columns-2' : ''
                        } ${activeSlideLayout === 'title' ? 'text-center' : ''}`}
                      />
                    )}
                  </div>

                  {showSlideNotes && (
                    <div className="rounded border border-[#D8DDE6] bg-white p-3">
                      <label
                        htmlFor="slide-speaker-notes"
                        className="block text-[11px] font-semibold text-[#525C6E] mb-1"
                      >
                        Заметки докладчика (слайд {activeSlideIdx + 1})
                      </label>
                      <textarea
                        id="slide-speaker-notes"
                        rows={2}
                        readOnly={readOnlyMode}
                        value={activeSlide.notes || ''}
                        onChange={(e) => {
                          const updated = slides.map((s, i) =>
                            i === activeSlideIdx ? { ...s, notes: e.target.value } : s
                          );
                          updateSlidesWithHistory(updated);
                        }}
                        placeholder="Добавьте заметки к выступлению..."
                        className="w-full resize-none bg-transparent text-xs text-[#1E2430] focus:outline-none"
                      />
                    </div>
                  )}
                </div>
              </div>
            )}

            {/* === OMNICORE BRIDGE SURFACE === */}
            {mode === 'omnicore' && (
              <div className="rounded border border-[#D8DDE6] bg-white p-6 space-y-5">
                <div className="flex flex-wrap items-start justify-between gap-3">
                  <div>
                    <h2 className="font-display text-sm font-semibold text-[#1E2430]">
                      Кроссплатформенная сборка OmniOffice (Windows + Android, 0% Google Services)
                    </h2>
                    <p className="mt-1 text-xs text-[#525C6E] max-w-2xl">
                      Приложение работает полностью автономно на устройстве (Local-First) с
                      поддержкой открытых форматов OpenXML (.docx, .xlsx, .pptx), единого бэкапа
                      .omnioffice.json и синхронизации WebDAV / Nextcloud. Google Диск подключается
                      только по желанию (папка <code className="font-mono">Мой диск / OmniOffice</code>).
                    </p>
                  </div>
                  <div className="flex flex-wrap gap-2">
                    <button
                      type="button"
                      onClick={onDownloadOmniOfficeZip}
                      className="inline-flex items-center gap-1.5 rounded-md bg-[#185ABD] px-3.5 py-2 text-xs font-semibold text-white hover:bg-[#144A9C] whitespace-nowrap shrink-0"
                    >
                      <FolderArchive className="h-3.5 w-3.5" aria-hidden="true" />
                      <span>OmniOffice_Package.zip</span>
                    </button>
                    <button
                      type="button"
                      onClick={onSaveAllToOmniOfficeDrive}
                      className="inline-flex items-center gap-1.5 rounded-md border border-[#185ABD] bg-white px-3.5 py-2 text-xs font-semibold text-[#185ABD] hover:bg-[#EFF6FF] whitespace-nowrap shrink-0"
                    >
                      <CloudUpload className="h-3.5 w-3.5" aria-hidden="true" />
                      <span>Сохранить в Google Диск / OmniOffice</span>
                    </button>
                  </div>
                </div>

                <div className="grid grid-cols-1 gap-4 sm:grid-cols-3 text-xs">
                  <div className="rounded border border-[#E2E5EC] p-4 space-y-1.5">
                    <div className="font-semibold text-[#185ABD]">Windows (.exe / .msi)</div>
                    <p className="text-[#525C6E] leading-relaxed">
                      Устанавливается как оффлайн-PWA (Service Worker) или собирается через Tauri v2 (
                      <code className="font-mono">/OmniOffice/tauri.conf.json</code>, ~15 МБ),
                      горячие клавиши MS Office и Split View.
                    </p>
                  </div>
                  <div className="rounded border border-[#E2E5EC] p-4 space-y-1.5">
                    <div className="font-semibold text-[#107C41]">Android (.apk / без GMS)</div>
                    <p className="text-[#525C6E] leading-relaxed">
                      Tauri v2 Mobile (minSdk 24) и Touch PWA. Никаких зависимостей от Google Play
                      Services — работает на любом AOSP / Huawei / GrapheneOS.
                    </p>
                  </div>
                  <div className="rounded border border-[#E2E5EC] p-4 space-y-1.5">
                    <div className="font-semibold text-[#464775]">Перенос и WebDAV без Google</div>
                    <p className="text-[#525C6E] leading-relaxed">
                      Встроен клиент WebDAV / Nextcloud + перенос всей рабочей сессии в 1 файл{' '}
                      <code className="font-mono">.omnioffice.json</code>.
                    </p>
                  </div>
                </div>
              </div>
            )}
          </div>

          {/* Split View Secondary Surface (Windows only) */}
          {splitView && devicePreview === 'windows' && !focusMode && (
            <div className="p-4 sm:p-6 bg-[#F8FAFC] space-y-3">
              <div className="flex items-center justify-between text-xs">
                <span className="font-semibold text-[#1E2430]">
                  {mode === 'excel'
                    ? `Связанный документ: ${wordTitle}`
                    : `Связанная таблица: ${excelTitle} (${activeSheet.name})`}
                </span>
                <button
                  type="button"
                  onClick={() => setMode(mode === 'excel' ? 'word' : 'excel')}
                  className="text-[11px] font-medium text-[#185ABD] hover:underline"
                >
                  Сделать активным
                </button>
              </div>

              {mode === 'excel' ? (
                <div className="rounded border border-[#D8DDE6] bg-white p-5">
                  <textarea
                    value={wordText}
                    onChange={(e) => handleWordChange(e.target.value)}
                    rows={14}
                    aria-label="Связанный документ OmniWord в Split View"
                    className="w-full resize-none border-0 bg-transparent text-xs leading-relaxed text-[#1E2430] focus:outline-none"
                  />
                </div>
              ) : (
                <div className="overflow-x-auto rounded border border-[#CBD5E1] bg-white">
                  <table className="w-full border-collapse text-left text-xs">
                    <thead>
                      <tr className="bg-[#F8FAFC] text-[#525C6E] border-b border-[#CBD5E1]">
                        <th className="w-8 border-r border-[#E2E5EC] py-1.5 text-center font-mono">#</th>
                        {Array.from({ length: Math.min(4, excelColCount) }).map((_, cIdx) => (
                          <th
                            key={cIdx}
                            className="border-r last:border-r-0 border-[#E2E5EC] px-2 py-1.5 font-mono text-center"
                          >
                            {colIndexToLetter(cIdx)}
                          </th>
                        ))}
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-[#E2E5EC]">
                      {Array.from({ length: 7 }).map((_, rIdx) => {
                        const rowNum = rIdx + 1;
                        return (
                          <tr key={rowNum} className={rowNum === 1 ? 'bg-[#F8FAFC] font-semibold' : ''}>
                            <td className="border-r border-[#E2E5EC] bg-[#F8FAFC] py-1 text-center font-mono text-[10px] text-[#64748B]">
                              {rowNum}
                            </td>
                            {Array.from({ length: Math.min(4, excelColCount) }).map((__, cIdx) => {
                              const ref = `${colIndexToLetter(cIdx)}${rowNum}`;
                              return (
                                <td
                                  key={ref}
                                  className="border-r last:border-r-0 border-[#E2E5EC] px-2 py-1.5 text-[11px]"
                                >
                                  {evaluateCellValue(ref, grid)}
                                </td>
                              );
                            })}
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              )}
            </div>
          )}

          {/* Right Drawer: Local Time-Travel Snapshots + Diff */}
          {rightPanel === 'snapshots' && !splitView && !focusMode && (
            <aside className="lg:col-span-4 bg-[#F8FAFC] p-4 space-y-4">
              <div className="flex items-center justify-between">
                <h2 className="font-display text-xs font-semibold text-[#1E2430]">
                  Локальные снапшоты Time-Travel
                </h2>
                <button
                  type="button"
                  onClick={() => setRightPanel('none')}
                  aria-label="Скрыть панель версий"
                  className="rounded p-1 text-[#64748B] hover:bg-[#E2E8F0]"
                >
                  <X className="h-3.5 w-3.5" />
                </button>
              </div>

              <div className="flex gap-1.5">
                <input
                  type="text"
                  value={snapshotLabel}
                  onChange={(e) => setSnapshotLabel(e.target.value)}
                  placeholder="Название точки (напр. Релиз 1.0)"
                  aria-label="Название локального снапшота"
                  className="flex-1 rounded border border-[#CBD5E1] bg-white px-2.5 py-1.5 text-xs focus:border-[#185ABD] focus:outline-none"
                />
                <button
                  type="button"
                  onClick={handleSaveLocalSnapshot}
                  className="inline-flex items-center gap-1 rounded bg-[#185ABD] px-3 py-1.5 text-xs font-semibold text-white hover:bg-[#144A9C] whitespace-nowrap shrink-0"
                >
                  <Save className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Снимок</span>
                </button>
              </div>

              {docSnapshots.length === 0 ? (
                <p className="text-xs text-[#64748B]">
                  Пока нет локальных снапшотов для этого документа. Нажмите «Снимок» или Ctrl+S,
                  чтобы зафиксировать текущее состояние и сравнивать изменения через Diff.
                </p>
              ) : (
                <ul className="space-y-2 max-h-60 overflow-y-auto">
                  {docSnapshots.map((snap) => (
                    <li
                      key={snap.id}
                      className="rounded border border-[#E2E5EC] bg-white p-2.5 text-xs space-y-1.5"
                    >
                      <div className="flex items-center justify-between gap-2">
                        <span className="font-semibold text-[#1E2430] truncate">{snap.label}</span>
                        <span className="font-mono text-[10px] tabular-nums text-[#64748B]">
                          {snap.summary}
                        </span>
                      </div>
                      <div className="text-[11px] text-[#64748B]">{snap.createdAt}</div>
                      <div className="flex items-center gap-2 pt-1">
                        <button
                          type="button"
                          onClick={() =>
                            setDiffTargetId((cur) => (cur === snap.id ? null : snap.id))
                          }
                          className="rounded border border-[#CBD5E1] px-2 py-0.5 text-[11px] font-medium text-[#334155] hover:bg-[#F8FAFC]"
                        >
                          {diffTargetId === snap.id ? 'Скрыть Diff' : 'Diff'}
                        </button>
                        <button
                          type="button"
                          onClick={() => handleRestoreSnapshot(snap)}
                          className="inline-flex items-center gap-1 rounded border border-[#185ABD] px-2 py-0.5 text-[11px] font-medium text-[#185ABD] hover:bg-[#EFF6FF]"
                        >
                          <RotateCcw className="h-3 w-3" aria-hidden="true" />
                          <span>Откатить</span>
                        </button>
                      </div>
                    </li>
                  ))}
                </ul>
              )}

              {diffTarget && (
                <div className="rounded border border-[#CBD5E1] bg-white p-3 space-y-2">
                  <div className="flex items-center justify-between text-[11px]">
                    <span className="font-semibold text-[#1E2430]">Сравнение с «{diffTarget.label}»</span>
                    <span className="font-mono tabular-nums">
                      <span className="text-[#107C41]">+{diffStats.added}</span>{' '}
                      <span className="text-[#B91C1C]">-{diffStats.removed}</span>
                    </span>
                  </div>
                  <div className="max-h-48 overflow-y-auto rounded bg-[#F8FAFC] p-2 font-mono text-[11px] space-y-0.5">
                    {diffLines.map((line, idx) => (
                      <div
                        key={idx}
                        className={
                          line.type === 'added'
                            ? 'bg-[#DCFCE7] text-[#14532D] px-1'
                            : line.type === 'removed'
                              ? 'bg-[#FEE2E2] text-[#7F1D1D] px-1 line-through'
                              : 'text-[#475569] px-1'
                        }
                      >
                        {line.type === 'added' ? '+ ' : line.type === 'removed' ? '- ' : '  '}
                        {line.text || ' '}
                      </div>
                    ))}
                  </div>
                </div>
              )}
            </aside>
          )}

          {/* Right Drawer: Review Comments */}
          {rightPanel === 'comments' && !splitView && !focusMode && (
            <aside className="lg:col-span-4 bg-[#F8FAFC] p-4 space-y-4">
              <div className="flex items-center justify-between">
                <h2 className="font-display text-xs font-semibold text-[#1E2430]">
                  Рецензирование и комментарии
                </h2>
                <button
                  type="button"
                  onClick={() => setRightPanel('none')}
                  aria-label="Скрыть панель комментариев"
                  className="rounded p-1 text-[#64748B] hover:bg-[#E2E8F0]"
                >
                  <X className="h-3.5 w-3.5" />
                </button>
              </div>

              <div className="space-y-2">
                <textarea
                  rows={2}
                  value={newCommentText}
                  onChange={(e) => setNewCommentText(e.target.value)}
                  placeholder="Добавить замечание или правку к документу..."
                  aria-label="Текст нового комментария"
                  className="w-full rounded border border-[#CBD5E1] bg-white p-2 text-xs focus:border-[#185ABD] focus:outline-none"
                />
                <button
                  type="button"
                  onClick={handleAddComment}
                  className="w-full rounded bg-[#185ABD] px-3 py-1.5 text-xs font-semibold text-white hover:bg-[#144A9C]"
                >
                  Добавить комментарий
                </button>
              </div>

              {docComments.length === 0 ? (
                <p className="text-xs text-[#64748B]">Для этого документа комментариев пока нет.</p>
              ) : (
                <ul className="space-y-2 max-h-72 overflow-y-auto">
                  {docComments.map((cmt) => (
                    <li
                      key={cmt.id}
                      className={`rounded border p-2.5 text-xs space-y-1.5 ${
                        cmt.resolved
                          ? 'border-[#E2E5EC] bg-[#F1F5F9] opacity-75'
                          : 'border-[#E2E5EC] bg-white'
                      }`}
                    >
                      <div className="flex items-center justify-between text-[11px] text-[#64748B]">
                        <span className="font-semibold text-[#1E2430]">{cmt.author}</span>
                        <span>{cmt.createdAt}</span>
                      </div>
                      <p className={cmt.resolved ? 'line-through text-[#64748B]' : 'text-[#334155]'}>
                        {cmt.text}
                      </p>
                      <div className="flex items-center gap-2 pt-1">
                        <button
                          type="button"
                          onClick={() =>
                            setComments((prev) =>
                              prev.map((item) =>
                                item.id === cmt.id ? { ...item, resolved: !item.resolved } : item
                              )
                            )
                          }
                          className="rounded border border-[#CBD5E1] px-2 py-0.5 text-[11px] font-medium text-[#107C41] hover:bg-[#ECFDF5]"
                        >
                          {cmt.resolved ? 'Вернуть' : 'Решено'}
                        </button>
                        <button
                          type="button"
                          onClick={() =>
                            setComments((prev) => prev.filter((item) => item.id !== cmt.id))
                          }
                          className="rounded px-2 py-0.5 text-[11px] text-[#64748B] hover:bg-[#FEF2F2] hover:text-[#B91C1C]"
                        >
                          Удалить
                        </button>
                      </div>
                    </li>
                  ))}
                </ul>
              )}
            </aside>
          )}

          {/* Right Drawer: WebDAV / Nextcloud Sync (Zero Google Services) */}
          {rightPanel === 'webdav' && !splitView && !focusMode && (
            <aside className="lg:col-span-4 bg-[#F8FAFC] p-4 space-y-4">
              <div className="flex items-center justify-between">
                <h2 className="font-display text-xs font-semibold text-[#1E2430]">
                  Синхронизация WebDAV / Nextcloud (без Google)
                </h2>
                <button
                  type="button"
                  onClick={() => setRightPanel('none')}
                  aria-label="Скрыть панель WebDAV"
                  className="rounded p-1 text-[#64748B] hover:bg-[#E2E8F0]"
                >
                  <X className="h-3.5 w-3.5" />
                </button>
              </div>
              <p className="text-[11px] leading-relaxed text-[#525C6E]">
                Отправляйте открытые файлы .docx/.xlsx/.pptx напрямую на ваш личный сервер Nextcloud,
                OwnCloud или WebDAV. Пароль используется только в оперативной памяти и никуда не
                сохраняется.
              </p>

              <div className="space-y-2.5 text-xs">
                <div>
                  <label htmlFor="webdav-url" className="block text-[11px] font-medium text-[#334155] mb-1">
                    URL WebDAV-сервера
                  </label>
                  <input
                    id="webdav-url"
                    type="url"
                    value={webDav.endpointUrl}
                    onChange={(e) => setWebDav((w) => ({ ...w, endpointUrl: e.target.value }))}
                    placeholder="https://cloud.example.com/remote.php/dav/files/user"
                    className="w-full rounded border border-[#CBD5E1] bg-white px-2.5 py-1.5 text-xs focus:border-[#107C41] focus:outline-none"
                  />
                </div>
                <div className="grid grid-cols-2 gap-2">
                  <div>
                    <label htmlFor="webdav-folder" className="block text-[11px] font-medium text-[#334155] mb-1">
                      Папка
                    </label>
                    <input
                      id="webdav-folder"
                      type="text"
                      value={webDav.remoteFolder}
                      onChange={(e) => setWebDav((w) => ({ ...w, remoteFolder: e.target.value }))}
                      className="w-full rounded border border-[#CBD5E1] bg-white px-2.5 py-1.5 text-xs focus:border-[#107C41] focus:outline-none"
                    />
                  </div>
                  <div>
                    <label htmlFor="webdav-user" className="block text-[11px] font-medium text-[#334155] mb-1">
                      Логин
                    </label>
                    <input
                      id="webdav-user"
                      type="text"
                      value={webDav.username}
                      onChange={(e) => setWebDav((w) => ({ ...w, username: e.target.value }))}
                      className="w-full rounded border border-[#CBD5E1] bg-white px-2.5 py-1.5 text-xs focus:border-[#107C41] focus:outline-none"
                    />
                  </div>
                </div>
                <div>
                  <label htmlFor="webdav-pass" className="block text-[11px] font-medium text-[#334155] mb-1">
                    Пароль приложения (только в памяти)
                  </label>
                  <input
                    id="webdav-pass"
                    type="password"
                    value={webDavPassword}
                    onChange={(e) => setWebDavPassword(e.target.value)}
                    placeholder="••••••••••••"
                    className="w-full rounded border border-[#CBD5E1] bg-white px-2.5 py-1.5 text-xs focus:border-[#107C41] focus:outline-none"
                  />
                </div>
                <button
                  type="button"
                  disabled={isSyncingWebDav}
                  onClick={handleWebDavPush}
                  className="w-full rounded bg-[#107C41] px-3 py-2 text-xs font-semibold text-white hover:bg-[#0D6635] disabled:opacity-60"
                >
                  {isSyncingWebDav
                    ? 'Отправка по WebDAV...'
                    : `Отправить текущий файл в /${webDav.remoteFolder || 'OmniOffice'}/`}
                </button>
              </div>
            </aside>
          )}
        </div>

        {/* Bottom Quiet Office Document Status Bar */}
        <div className="flex flex-wrap items-center justify-between gap-2 border-t border-[#E2E5EC] bg-[#F8FAFC] px-3 py-1.5 text-[11px] text-[#525C6E]">
          <span className="font-mono tabular-nums">{docStats}</span>
          <div className="flex items-center gap-3">
            <span>Автосохранение: Локально</span>
            <span aria-hidden="true">·</span>
            <span className="font-mono tabular-nums">{canvasZoom}%</span>
          </div>
        </div>
      </div>

      {/* Fullscreen Presenter Mode Overlay with Elapsed Timer, Auto-Play & Progress Bar */}
      {isPresenting && (
        <div
          role="dialog"
          aria-modal="true"
          aria-label="Режим показа слайдов OmniSlides"
          className="fixed inset-0 z-50 flex flex-col justify-between bg-[#0F172A] p-8 sm:p-12 text-white"
        >
          <div className="flex items-center justify-between gap-3 text-xs text-white/75">
            <div className="flex items-center gap-3 font-mono tabular-nums">
              <span>
                OmniSlides · Слайд {activeSlideIdx + 1} / {slides.length}
              </span>
              <span aria-hidden="true">·</span>
              <span>Время: {formatTimer(presenterElapsedSec)}</span>
            </div>
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={() => setPresenterAutoPlay((v) => !v)}
                className={`inline-flex items-center gap-1 rounded border px-3 py-1 text-xs font-medium transition-colors ${
                  presenterAutoPlay
                    ? 'border-[#C43E1C] bg-[#C43E1C] text-white'
                    : 'border-white/25 text-white hover:bg-white/10'
                }`}
              >
                {presenterAutoPlay ? (
                  <Pause className="h-3.5 w-3.5" aria-hidden="true" />
                ) : (
                  <Play className="h-3.5 w-3.5" aria-hidden="true" />
                )}
                <span>{presenterAutoPlay ? 'Автопоказ: Вкл (5с)' : 'Автопоказ'}</span>
              </button>
              <button
                type="button"
                onClick={() => setIsPresenting(false)}
                className="rounded border border-white/25 px-3 py-1 text-xs font-medium text-white hover:bg-white/10"
              >
                Выйти (Esc)
              </button>
            </div>
          </div>

          <div className="mx-auto max-w-4xl space-y-6">
            <h2 className="font-display text-3xl sm:text-5xl font-bold leading-tight">
              {activeSlide.title}
            </h2>
            <p className="text-base sm:text-lg text-white/75">{activeSlide.subtitle}</p>
            <div className="whitespace-pre-wrap text-lg sm:text-xl leading-relaxed text-white/95">
              {activeSlide.body}
            </div>
            {activeSlide.notes && (
              <div className="mt-6 rounded border border-white/15 bg-white/5 px-4 py-2.5 text-xs text-white/70">
                Заметка докладчика: {activeSlide.notes}
              </div>
            )}
          </div>

          <div className="space-y-4">
            <div className="h-1 w-full overflow-hidden rounded-full bg-white/15">
              <div
                className="h-full bg-[#C43E1C] transition-all duration-300"
                style={{ width: `${Math.round(((activeSlideIdx + 1) / slides.length) * 100)}%` }}
              />
            </div>
            <div className="flex items-center justify-center gap-4">
              <button
                type="button"
                disabled={activeSlideIdx === 0}
                onClick={() => setActiveSlideIdx((i) => Math.max(0, i - 1))}
                className="inline-flex items-center gap-1 rounded border border-white/25 px-4 py-2 text-xs font-medium hover:bg-white/10 disabled:opacity-35"
              >
                <ChevronLeft className="h-4 w-4" />
                <span>Назад</span>
              </button>
              <button
                type="button"
                disabled={activeSlideIdx >= slides.length - 1}
                onClick={() => setActiveSlideIdx((i) => Math.min(slides.length - 1, i + 1))}
                className="inline-flex items-center gap-1 rounded bg-[#C43E1C] px-4 py-2 text-xs font-semibold hover:bg-[#A63214] disabled:opacity-35"
              >
                <span>Далее</span>
                <ChevronRight className="h-4 w-4" />
              </button>
            </div>
          </div>
        </div>
      )}

      {/* MS Office Keyboard Shortcuts Cheat-Sheet Modal */}
      <KeyboardShortcutsModal open={shortcutsOpen} onClose={() => setShortcutsOpen(false)} />
    </div>
  );
}
