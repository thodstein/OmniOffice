import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import type { User } from 'firebase/auth';
import JSZip from 'jszip';
import {
  Bot,
  CheckCircle2,
  CloudUpload,
  Download,
  Eye,
  FileArchive,
  FileSpreadsheet,
  FileText,
  FolderKanban,
  FolderOpen,
  GitBranch,
  HardDriveDownload,
  HardDriveUpload,
  Keyboard,
  LayoutTemplate,
  Maximize2,
  Mic,
  Minimize2,
  Moon,
  Presentation,
  QrCode,
  Search,
  ShieldCheck,
  Sparkles,
  SpellCheck2,
  Sun,
  X,
} from 'lucide-react';
import { AiCopilotPanel } from './components/AiCopilotPanel';
import {
  CommandPaletteModal,
  type CommandPaletteAction,
  type CrossDocSearchHit,
  type SemanticInputChunk,
} from './components/CommandPaletteModal';
import { ConfirmDialog } from './components/ConfirmDialog';
import { DocumentLibraryModal } from './components/DocumentLibraryModal';
import { KeyboardShortcutsModal } from './components/KeyboardShortcutsModal';
import { NativeFilesHubView } from './components/NativeFilesHubView';
import {
  OmniExcelEditor,
  type CellStyle,
  type ExcelWorkbookState,
} from './components/OmniExcelEditor';
import {
  OmniSlidesEditor,
  type SlidesDeckState,
} from './components/OmniSlidesEditor';
import {
  OmniWordEditor,
  type WordDocumentState,
} from './components/OmniWordEditor';
import { SuiteAuditModal } from './components/SuiteAuditModal';
import { TemplateGalleryModal } from './components/TemplateGalleryModal';
import { ProToolkitModal } from './components/ProToolkitModal';
import { VoiceFloatingHud } from './components/VoiceFloatingHud';
import { VoiceControlModal, type VoiceHistoryEntry } from './components/VoiceControlModal';
import { DocxPreviewModal } from './components/DocxPreviewModal';
import { DiagramStudioModal } from './components/DiagramStudioModal';
import { SyncHubModal, type WorkspaceSyncPayload } from './components/SyncHubModal';
import { SpellcheckModal } from './components/SpellcheckModal';
import {
  createSpeechRecognitionSession,
  parseVoiceCommand,
  speakVoiceText,
  stopSpeaking,
  isSpeechRecognitionSupported,
  type VoiceAppContext,
  type VoiceParseResult,
} from './utils/voiceEngine';
import {
  createOfflineWhisperSession,
  ensureWhisperPipeline,
  loadVoiceEngineMode,
  saveVoiceEngineMode,
  type OfflineWhisperSession,
  type VoiceEngineMode,
  type WhisperLoadProgress,
  type WhisperModelId,
} from './utils/offlineWhisperStt';
import { extractSyncRoomFromSearch } from './utils/syncProtocols';
import {
  applySmartRussianTypography,
  buildRussianInvoiceHtml,
  numberHeadingsAndBuildToc,
  redactPiiLocal,
} from './utils/proOfficeFeatures';
import {
  createLibraryEntry,
  deleteLibraryEntry,
  duplicateLibraryEntry,
  loadLibraryFromStorage,
  saveLibraryToStorage,
  togglePinEntry,
  upsertLibraryEntry,
  type DocumentLibraryEntry,
  type LibraryDocModule,
} from './utils/documentLibrary';
import {
  runUnifiedSuiteAudit,
  type SuiteAuditIssue,
  type SuiteAuditReport,
} from './utils/suiteAuditor';
import type { DocumentCommandOp } from './utils/aiDocumentActions';
import type { CellGrid } from './utils/formulaEngine';
import { clearCachedToken, googleSignIn, initAuth, logout } from './services/googleAuth';
import {
  deleteDriveFile,
  downloadDriveFileBuffer,
  DriveAuthError,
  listDriveFiles,
  readDriveFileContent,
  saveBundleToOmniOfficeFolder,
} from './services/googleDrive';
import {
  getNativeLaunchFilePath,
  parseDocxViaRust,
  parsePptxViaRust,
  parseXlsxViaRust,
  readDocumentFromPathNative,
} from './services/nativeBridge';
import {
  checkForGitHubUpdate,
  loadAutoUpdateSettings,
  saveAutoUpdateSettings,
} from './services/autoUpdateService';
import { createGlobalSearchIndex, type SearchableDocumentEntry } from './utils/globalSearchEngine';
import type { DriveFileItem } from './types/office';
import {
  buildPptxBlob,
  buildXlsxBlob,
  parseCsvToGrid,
  parsePptxBuffer,
  parseXlsxBuffer,
  type ExcelSheetData,
  type SlideDocumentItem,
} from './utils/openXmlCodecs';
import {
  buildRichDocxBlob,
  parseDocxToRichHtml,
  plainTextToRichHtml,
} from './utils/richDocxCodec';

type MainSection = 'office' | 'files';
type ActiveOfficeMode = 'word' | 'excel' | 'powerpoint';

interface PendingConfirmAction {
  type: 'save-omnioffice-folder' | 'delete-drive-file';
  title: string;
  description: string;
  details: string[];
  confirmLabel: string;
  variant: 'primary' | 'danger';
  fileToDelete?: DriveFileItem;
}

function downloadBlob(content: Blob | string, filename: string, mimeType?: string) {
  const blob =
    content instanceof Blob ? content : new Blob([content], { type: mimeType || 'text/plain' });
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = filename;
  document.body.appendChild(anchor);
  anchor.click();
  document.body.removeChild(anchor);
  URL.revokeObjectURL(url);
}

const MODE_META: Record<
  ActiveOfficeMode,
  { label: string; ext: string; barBg: string; activeTabText: string }
> = {
  word: {
    label: 'Word',
    ext: '.docx',
    barBg: 'bg-[#185ABD]',
    activeTabText: 'text-[#185ABD]',
  },
  excel: {
    label: 'Excel',
    ext: '.xlsx',
    barBg: 'bg-[#107C41]',
    activeTabText: 'text-[#107C41]',
  },
  powerpoint: {
    label: 'PowerPoint',
    ext: '.pptx',
    barBg: 'bg-[#C43E1C]',
    activeTabText: 'text-[#C43E1C]',
  },
};

export default function App() {
  // Launches immediately into the full MS Office workspace (zero Google gate, zero splash wall)
  const [section, setSection] = useState<MainSection>('office');
  const [officeMode, setOfficeMode] = useState<ActiveOfficeMode>('word');
  const [commandPaletteOpen, setCommandPaletteOpen] = useState(false);
  const [shortcutsOpen, setShortcutsOpen] = useState(false);
  const [aiPanelOpen, setAiPanelOpen] = useState(false);
  const [templateGalleryOpen, setTemplateGalleryOpen] = useState(false);
  const [proToolkitOpen, setProToolkitOpen] = useState(false);
  const [libraryOpen, setLibraryOpen] = useState(false);
  const [libraryEntries, setLibraryEntries] = useState<DocumentLibraryEntry[]>(() =>
    loadLibraryFromStorage()
  );
  const [auditOpen, setAuditOpen] = useState(false);
  const [auditReport, setAuditReport] = useState<SuiteAuditReport | null>(null);
  const [focusMode, setFocusMode] = useState(false);
  const [voiceModalOpen, setVoiceModalOpen] = useState(false);
  const [docxPreviewOpen, setDocxPreviewOpen] = useState(false);
  const [diagramStudioOpen, setDiagramStudioOpen] = useState(false);
  const [spellcheckOpen, setSpellcheckOpen] = useState(false);
  const [initialSyncRoom] = useState<string | null>(() =>
    typeof window !== 'undefined' ? extractSyncRoomFromSearch(window.location.search) : null
  );
  const [syncHubOpen, setSyncHubOpen] = useState<boolean>(() => Boolean(initialSyncRoom));
  const [voiceEngineMode, setVoiceEngineMode] = useState<VoiceEngineMode>(() => loadVoiceEngineMode());
  const [whisperModelId, setWhisperModelId] = useState<WhisperModelId>('Xenova/whisper-tiny');
  const [whisperProgress, setWhisperProgress] = useState<WhisperLoadProgress | null>(null);
  const [isVoiceListening, setIsVoiceListening] = useState(false);
  const [lastVoiceTranscript, setLastVoiceTranscript] = useState<string>('');
  const [lastVoiceResult, setLastVoiceResult] = useState<VoiceParseResult | null>(null);
  const [voiceHistory, setVoiceHistory] = useState<VoiceHistoryEntry[]>([]);
  const [isSpeakingTts, setIsSpeakingTts] = useState(false);
  const voiceSessionRef = useRef<ReturnType<typeof createSpeechRecognitionSession> | null>(null);
  const whisperSessionRef = useRef<OfflineWhisperSession | null>(null);
  const voiceContextRef = useRef<VoiceAppContext>({
    activeModule: 'word',
    isDarkMode: false,
  });
  const executeVoiceActionRef = useRef<(res: VoiceParseResult) => void>(() => {});

  // Feature 20: MS Office Dark Chrome theme toggle (persisted)
  const [darkChrome, setDarkChrome] = useState<boolean>(() => {
    try {
      return window.localStorage.getItem('omnioffice_dark_chrome') === '1';
    } catch {
      return false;
    }
  });

  // Incoming files opened from Disk / Rust FS / Google Drive / Workspace Backup
  const [incomingWord, setIncomingWord] = useState<{
    id: string;
    title: string;
    content: string;
  } | null>(null);
  const [incomingExcel, setIncomingExcel] = useState<{
    id: string;
    title: string;
    sheets: ExcelSheetData[];
    stylesBySheet?: Record<string, Record<string, CellStyle>>;
  } | null>(null);
  const [incomingSlides, setIncomingSlides] = useState<{
    id: string;
    title: string;
    slides: SlideDocumentItem[];
  } | null>(null);

  // Cross-App & AI Copilot Live Bridges
  const [incomingWordAppend, setIncomingWordAppend] = useState<{
    id: string;
    html: string;
  } | null>(null);
  const [incomingExcelFormula, setIncomingExcelFormula] = useState<{
    id: string;
    formula: string;
  } | null>(null);
  const [incomingExcelTable, setIncomingExcelTable] = useState<{
    id: string;
    rows: string[][];
  } | null>(null);
  const [incomingSlideAppend, setIncomingSlideAppend] = useState<{
    id: string;
    slide: SlideDocumentItem;
  } | null>(null);
  const [incomingWordCommands, setIncomingWordCommands] = useState<{
    id: string;
    ops: DocumentCommandOp[];
  } | null>(null);
  const [incomingExcelCommands, setIncomingExcelCommands] = useState<{
    id: string;
    ops: DocumentCommandOp[];
  } | null>(null);
  const [incomingSlidesCommands, setIncomingSlidesCommands] = useState<{
    id: string;
    ops: DocumentCommandOp[];
  } | null>(null);
  const [canUndoAiCommand, setCanUndoAiCommand] = useState(false);
  const aiUndoStackRef = useRef<
    Array<{
      word: { title: string; html: string; headerText?: string; footerText?: string; watermarkText?: string };
      excel: { title: string; sheets: ExcelSheetData[]; stylesBySheet?: Record<string, Record<string, CellStyle>> };
      slides: { title: string; slides: SlideDocumentItem[] };
    }>
  >([]);
  const [pendingAiPrompt, setPendingAiPrompt] = useState<{
    id: string;
    prompt: string;
  } | null>(null);

  const triggerAiPrompt = useCallback((mode: ActiveOfficeMode, prompt: string) => {
    setOfficeMode(mode);
    setSection('office');
    setAiPanelOpen(true);
    setPendingAiPrompt({ id: `ai-trig-${Date.now()}`, prompt });
  }, []);

  const backupFileInputRef = useRef<HTMLInputElement | null>(null);

  // Optional Google Drive state (never blocks app startup)
  const [user, setUser] = useState<User | null>(null);
  const [accessToken, setAccessToken] = useState<string | null>(null);
  const [isLoggingIn, setIsLoggingIn] = useState(false);
  const [driveFiles, setDriveFiles] = useState<DriveFileItem[]>([]);
  const [isLoadingDrive, setIsLoadingDrive] = useState(false);
  const [pendingConfirm, setPendingConfirm] = useState<PendingConfirmAction | null>(null);
  const [isConfirmBusy, setIsConfirmBusy] = useState(false);
  const [toastMessage, setToastMessage] = useState<string | null>(null);

  // Live snapshots of all 3 editors for instant ZIP & optional Drive export without re-renders
  const wordRef = useRef<WordDocumentState>({
    title: 'Документ_OmniOffice',
    html: '<h1>Документ OmniOffice</h1><p>Нативный офисный пакет Windows + Android на ядре Rust.</p>',
    plainText: 'Документ OmniOffice',
  });
  const excelRef = useRef<ExcelWorkbookState>({
    title: 'Финансовый_План',
    sheets: [{ id: 'sheet-1', name: 'Бюджет и KPI', grid: {} }],
    csv: '',
  });
  const slidesRef = useRef<SlidesDeckState>({
    title: 'Презентация_OmniOffice',
    slides: [
      {
        id: 'sl-1',
        title: 'OmniOffice',
        subtitle: 'Windows + Android (Rust)',
        body: '• Word (.docx)\n• Excel (.xlsx)\n• PowerPoint (.pptx)',
      },
    ],
    json: '[]',
  });

  const handleWordStateChange = useCallback((state: WordDocumentState) => {
    wordRef.current = state;
  }, []);

  const handleExcelStateChange = useCallback((state: ExcelWorkbookState) => {
    excelRef.current = state;
  }, []);

  const handleSlidesStateChange = useCallback((state: SlidesDeckState) => {
    slidesRef.current = state;
  }, []);

  const showToast = useCallback((msg: string) => {
    setToastMessage(msg);
  }, []);

  const toggleDarkChrome = useCallback(() => {
    setDarkChrome((prev) => {
      const next = !prev;
      try {
        window.localStorage.setItem('omnioffice_dark_chrome', next ? '1' : '0');
      } catch {
        // Ignore storage quota errors
      }
      return next;
    });
  }, []);

  useEffect(() => {
    window.scrollTo({ top: 0, behavior: 'auto' });
  }, [section, officeMode]);

  useEffect(() => {
    document.documentElement.classList.toggle('dark', darkChrome);
  }, [darkChrome]);

  const handleSendTableToWord = useCallback(
    (htmlTable: string) => {
      setIncomingWordAppend({ id: `tbl-${Date.now()}`, html: htmlTable });
      setOfficeMode('word');
      setSection('office');
      showToast('Таблица из OmniExcel вставлена в документ OmniWord.');
    },
    [showToast]
  );

  const handleSendKpiToSlides = useCallback(
    (slide: SlideDocumentItem) => {
      setIncomingSlideAppend({ id: `kpi-${Date.now()}`, slide });
      setOfficeMode('powerpoint');
      setSection('office');
      showToast('KPI-слайд из OmniExcel добавлен в презентацию OmniSlides.');
    },
    [showToast]
  );

  // Feature 19: Full Workspace Snapshot Export & Restore (.omnioffice.json)
  const handleExportWorkspaceBackup = useCallback(() => {
    const payload = {
      format: 'omnioffice-workspace-backup',
      version: 2,
      exportedAt: new Date().toISOString(),
      word: {
        title: wordRef.current.title,
        html: wordRef.current.html,
      },
      excel: {
        title: excelRef.current.title,
        sheets: excelRef.current.sheets,
        stylesBySheet: excelRef.current.stylesBySheet || {},
      },
      slides: {
        title: slidesRef.current.title,
        slides: slidesRef.current.slides,
      },
    };
    const dateStamp = new Date().toISOString().slice(0, 10);
    downloadBlob(
      JSON.stringify(payload, null, 2),
      `OmniOffice_Backup_${dateStamp}.omnioffice.json`,
      'application/json;charset=utf-8'
    );
    showToast('Полная резервная копия рабочего пространства (.omnioffice.json) сохранена.');
  }, [showToast]);

  const handleRestoreWorkspaceBackup = useCallback(
    async (file: File) => {
      try {
        const text = await file.text();
        const parsed = JSON.parse(text) as {
          word?: { title?: string; html?: string };
          excel?: {
            title?: string;
            sheets?: ExcelSheetData[];
            stylesBySheet?: Record<string, Record<string, CellStyle>>;
          };
          slides?: { title?: string; slides?: SlideDocumentItem[] };
        };
        const stamp = `restore-${Date.now()}`;
        let restoredParts = 0;

        if (parsed.word && typeof parsed.word.html === 'string') {
          setIncomingWord({
            id: `${stamp}-w`,
            title: parsed.word.title || 'Восстановленный_Документ',
            content: parsed.word.html,
          });
          restoredParts += 1;
        }
        if (parsed.excel && Array.isArray(parsed.excel.sheets) && parsed.excel.sheets.length > 0) {
          setIncomingExcel({
            id: `${stamp}-e`,
            title: parsed.excel.title || 'Восстановленная_Книга',
            sheets: parsed.excel.sheets,
            stylesBySheet: parsed.excel.stylesBySheet,
          });
          restoredParts += 1;
        }
        if (parsed.slides && Array.isArray(parsed.slides.slides) && parsed.slides.slides.length > 0) {
          setIncomingSlides({
            id: `${stamp}-s`,
            title: parsed.slides.title || 'Восстановленная_Презентация',
            slides: parsed.slides.slides,
          });
          restoredParts += 1;
        }

        if (restoredParts === 0) {
          showToast('Файл не содержит корректных данных резервной копии OmniOffice.');
          return;
        }
        setSection('office');
        showToast(`Восстановлено из бэкапа «${file.name}» (модулей: ${restoredParts}/3).`);
      } catch (err) {
        showToast(
          err instanceof Error ? `Ошибка чтения бэкапа: ${err.message}` : 'Некорректный JSON-файл бэкапа.'
        );
      }
    },
    [showToast]
  );

  useEffect(() => {
    if (!toastMessage) return;
    const timer = window.setTimeout(() => setToastMessage(null), 5000);
    return () => window.clearTimeout(timer);
  }, [toastMessage]);

  useEffect(() => {
    const upd = loadAutoUpdateSettings();
    if (!upd.autoCheckOnLaunch || !upd.githubRepo) return;
    const lastMs = upd.lastCheckedAt ? Date.parse(upd.lastCheckedAt) : 0;
    // Check at most once every 6 hours automatically on launch
    if (lastMs && Date.now() - lastMs < 6 * 60 * 60 * 1000) return;
    let cancelled = false;
    void checkForGitHubUpdate(upd.githubRepo).then((res) => {
      if (cancelled) return;
      saveAutoUpdateSettings({ ...upd, lastCheckedAt: new Date().toISOString() });
      if (
        res.status === 'update-available' &&
        res.latestRelease &&
        res.latestRelease.version !== upd.skippedVersion
      ) {
        showToast(
          `Доступно обновление OmniOffice v${res.latestRelease.version}. Откройте «Файлы и Сборка (Rust)» для загрузки.`
        );
      }
    });
    return () => {
      cancelled = true;
    };
  }, [showToast]);

  // Persist Document Library entries to localStorage
  useEffect(() => {
    saveLibraryToStorage(libraryEntries);
  }, [libraryEntries]);

  // Global Keyboard Shortcuts: Ctrl+K, Ctrl+O, Ctrl+Shift+F, Ctrl+Shift+A, Ctrl+/, Alt+V, Esc
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      const key = e.key.toLowerCase();
      if ((e.ctrlKey || e.metaKey) && key === 'k') {
        e.preventDefault();
        setCommandPaletteOpen((open) => !open);
      } else if ((e.ctrlKey || e.metaKey) && !e.shiftKey && key === 'o') {
        e.preventDefault();
        setLibraryOpen((open) => !open);
      } else if ((e.ctrlKey || e.metaKey) && e.shiftKey && key === 'f') {
        e.preventDefault();
        setFocusMode((v) => !v);
      } else if ((e.ctrlKey || e.metaKey) && e.shiftKey && key === 'a') {
        e.preventDefault();
        setAiPanelOpen((open) => !open);
      } else if ((e.ctrlKey || e.metaKey) && e.key === '/') {
        e.preventDefault();
        setShortcutsOpen((open) => !open);
      } else if (e.altKey && (key === 'v' || key === 'м')) {
        e.preventDefault();
        setVoiceModalOpen((open) => !open);
      } else if (
        e.key === 'Escape' &&
        focusMode &&
        !commandPaletteOpen &&
        !libraryOpen &&
        !auditOpen &&
        !voiceModalOpen &&
        !proToolkitOpen &&
        !templateGalleryOpen &&
        !shortcutsOpen &&
        !docxPreviewOpen &&
        !diagramStudioOpen &&
        !syncHubOpen &&
        !spellcheckOpen
      ) {
        setFocusMode(false);
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [
    focusMode,
    commandPaletteOpen,
    libraryOpen,
    auditOpen,
    voiceModalOpen,
    proToolkitOpen,
    templateGalleryOpen,
    shortcutsOpen,
    docxPreviewOpen,
    diagramStudioOpen,
    syncHubOpen,
    spellcheckOpen,
  ]);

  const getActiveDocumentContext = useCallback((): string => {
    if (officeMode === 'word') {
      return `Заголовок: ${wordRef.current.title}\n\nТекст:\n${wordRef.current.plainText}`;
    }
    if (officeMode === 'excel') {
      const sheetDetails = excelRef.current.sheets
        .slice(0, 4)
        .map((sh) => {
          const cells = Object.entries(sh.grid)
            .slice(0, 120)
            .map(([ref, val]) => `${ref}: ${val}`)
            .join(' | ');
          return `Лист «${sh.name}»: ${cells}`;
        })
        .join('\n');
      return `Книга: ${excelRef.current.title}\n${sheetDetails}\n\nCSV активного листа:\n${excelRef.current.csv}`;
    }
    return `Презентация: ${slidesRef.current.title}\nСлайды:\n${slidesRef.current.slides
      .map((s, idx) => `${idx + 1}. [${s.layout || 'bullets'}] ${s.title} — ${s.subtitle}\n${s.body}`)
      .join('\n\n')}`;
  }, [officeMode]);

  const executeAiCommandBatch = useCallback(
    (ops: DocumentCommandOp[]) => {
      if (!ops || ops.length === 0) return;
      aiUndoStackRef.current = [
        ...aiUndoStackRef.current.slice(-9),
        {
          word: {
            title: wordRef.current.title,
            html: wordRef.current.html,
            headerText: wordRef.current.headerText,
            footerText: wordRef.current.footerText,
            watermarkText: wordRef.current.watermarkText,
          },
          excel: {
            title: excelRef.current.title,
            sheets: JSON.parse(JSON.stringify(excelRef.current.sheets)) as ExcelSheetData[],
            stylesBySheet: excelRef.current.stylesBySheet,
          },
          slides: {
            title: slidesRef.current.title,
            slides: JSON.parse(JSON.stringify(slidesRef.current.slides)) as SlideDocumentItem[],
          },
        },
      ];
      setCanUndoAiCommand(true);

      const wordOps = ops.filter((o) => o.type.startsWith('word_'));
      const excelOps = ops.filter((o) => o.type.startsWith('excel_'));
      const slidesOps = ops.filter((o) => o.type.startsWith('slides_'));
      const switchOp = ops.find((o) => o.type === 'switch_module');

      const stamp = `${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;
      if (wordOps.length > 0) setIncomingWordCommands({ id: `wc-${stamp}`, ops: wordOps });
      if (excelOps.length > 0) setIncomingExcelCommands({ id: `ec-${stamp}`, ops: excelOps });
      if (slidesOps.length > 0) setIncomingSlidesCommands({ id: `sc-${stamp}`, ops: slidesOps });

      if (switchOp && switchOp.type === 'switch_module') {
        setOfficeMode(switchOp.mode);
        setSection('office');
      } else if (excelOps.length > 0 && wordOps.length === 0 && slidesOps.length === 0) {
        setOfficeMode('excel');
        setSection('office');
      } else if (slidesOps.length > 0 && wordOps.length === 0 && excelOps.length === 0) {
        setOfficeMode('powerpoint');
        setSection('office');
      } else if (wordOps.length > 0 && excelOps.length === 0 && slidesOps.length === 0) {
        setOfficeMode('word');
        setSection('office');
      }

      showToast(`ИИ выполнил операций в документе: ${ops.length}.`);
    },
    [showToast]
  );

  const undoLastAiCommandBatch = useCallback((): boolean => {
    const prev = aiUndoStackRef.current.pop();
    setCanUndoAiCommand(aiUndoStackRef.current.length > 0);
    if (!prev) {
      showToast('Нет операций ИИ для отката.');
      return false;
    }
    const stamp = `undo-${Date.now()}`;
    setIncomingWordCommands({
      id: stamp,
      ops: [
        { type: 'word_replace_html', title: prev.word.title, html: prev.word.html },
        {
          type: 'word_set_header_footer',
          headerText: prev.word.headerText,
          footerText: prev.word.footerText,
          watermarkText: prev.word.watermarkText,
        },
      ],
    });
    setIncomingExcel({
      id: stamp,
      title: prev.excel.title,
      sheets: prev.excel.sheets,
      stylesBySheet: prev.excel.stylesBySheet,
    });
    setIncomingSlides({
      id: stamp,
      title: prev.slides.title,
      slides: prev.slides.slides,
    });
    showToast('Правки ИИ отменены — документы восстановлены.');
    return true;
  }, [showToast]);

  const getLiveVoiceContext = useCallback((): VoiceAppContext => {
    const slidesList = slidesRef.current.slides || [];
    const activeSlideIdx = slidesRef.current.activeIndex ?? 0;
    const activeSlide = slidesList[activeSlideIdx] || slidesList[0];
    return {
      activeModule: section === 'files' ? 'files' : officeMode,
      isDarkMode: darkChrome,
      wordText: wordRef.current.plainText,
      excelActiveCell: excelRef.current.selectedCell || 'C7',
      excelActiveCellValue: excelRef.current.selectedCellValue,
      activeSlideNotes: activeSlide?.notes,
    };
  }, [section, officeMode, darkChrome]);

  const handleSaveModuleToLibrary = useCallback(
    (mod: LibraryDocModule) => {
      if (mod === 'word') {
        const entry = createLibraryEntry({
          module: 'word',
          title: wordRef.current.title || 'Документ Word',
          wordPayload: {
            html: wordRef.current.html,
            plainText: wordRef.current.plainText,
          },
        });
        setLibraryEntries((prev) => upsertLibraryEntry(prev, entry));
        showToast(`Документ Word «${entry.title}» сохранён в библиотеку.`);
      } else if (mod === 'excel') {
        const entry = createLibraryEntry({
          module: 'excel',
          title: excelRef.current.title || 'Книга Excel',
          excelPayload: {
            sheets: JSON.parse(JSON.stringify(excelRef.current.sheets)) as ExcelSheetData[],
            stylesBySheet: excelRef.current.stylesBySheet,
          },
        });
        setLibraryEntries((prev) => upsertLibraryEntry(prev, entry));
        showToast(`Книга Excel «${entry.title}» сохранена в библиотеку.`);
      } else {
        const entry = createLibraryEntry({
          module: 'powerpoint',
          title: slidesRef.current.title || 'Презентация',
          slidesPayload: {
            slides: JSON.parse(JSON.stringify(slidesRef.current.slides)) as SlideDocumentItem[],
          },
        });
        setLibraryEntries((prev) => upsertLibraryEntry(prev, entry));
        showToast(`Презентация «${entry.title}» сохранена в библиотеку.`);
      }
    },
    [showToast]
  );

  const handleSaveAllThreeToLibrary = useCallback(() => {
    const wEntry = createLibraryEntry({
      module: 'word',
      title: wordRef.current.title || 'Документ Word',
      wordPayload: {
        html: wordRef.current.html,
        plainText: wordRef.current.plainText,
      },
    });
    const eEntry = createLibraryEntry({
      module: 'excel',
      title: excelRef.current.title || 'Книга Excel',
      excelPayload: {
        sheets: JSON.parse(JSON.stringify(excelRef.current.sheets)) as ExcelSheetData[],
        stylesBySheet: excelRef.current.stylesBySheet,
      },
    });
    const sEntry = createLibraryEntry({
      module: 'powerpoint',
      title: slidesRef.current.title || 'Презентация',
      slidesPayload: {
        slides: JSON.parse(JSON.stringify(slidesRef.current.slides)) as SlideDocumentItem[],
      },
    });
    setLibraryEntries((prev) =>
      upsertLibraryEntry(upsertLibraryEntry(upsertLibraryEntry(prev, wEntry), eEntry), sEntry)
    );
    showToast('Сохранены все 3 документа пакета (Word, Excel и PowerPoint) в библиотеку.');
  }, [showToast]);

  const handleOpenLibraryEntry = useCallback(
    (entry: DocumentLibraryEntry) => {
      const stamp = `lib-${Date.now()}`;
      if (entry.module === 'word' && entry.wordPayload) {
        setIncomingWord({ id: stamp, title: entry.title, content: entry.wordPayload.html });
        setOfficeMode('word');
        setSection('office');
      } else if (entry.module === 'excel' && entry.excelPayload) {
        setIncomingExcel({
          id: stamp,
          title: entry.title,
          sheets: entry.excelPayload.sheets,
          stylesBySheet: entry.excelPayload.stylesBySheet,
        });
        setOfficeMode('excel');
        setSection('office');
      } else if (entry.module === 'powerpoint' && entry.slidesPayload) {
        setIncomingSlides({ id: stamp, title: entry.title, slides: entry.slidesPayload.slides });
        setOfficeMode('powerpoint');
        setSection('office');
      }
      setLibraryOpen(false);
      showToast(`Открыт документ из библиотеки: «${entry.title}».`);
    },
    [showToast]
  );

  const runSuiteAuditNow = useCallback(() => {
    const report = runUnifiedSuiteAudit({
      word: {
        title: wordRef.current.title,
        html: wordRef.current.html,
        plainText: wordRef.current.plainText,
      },
      excel: {
        title: excelRef.current.title,
        sheets: excelRef.current.sheets,
      },
      slides: {
        title: slidesRef.current.title,
        slides: slidesRef.current.slides,
      },
    });
    setAuditReport(report);
    return report;
  }, []);

  const handleOpenSuiteAudit = useCallback(() => {
    runSuiteAuditNow();
    setAuditOpen(true);
  }, [runSuiteAuditNow]);

  const handleJumpToAuditIssue = useCallback(
    (issue: SuiteAuditIssue) => {
      const target = issue.jumpTarget;
      if (!target) return;
      setSection('office');
      setOfficeMode(target.module);
      if (target.module === 'excel') {
        const ops: DocumentCommandOp[] = [];
        if (target.sheetName) ops.push({ type: 'excel_select_sheet', sheetName: target.sheetName });
        if (target.cellRef) ops.push({ type: 'excel_select_cell', cell: target.cellRef });
        if (ops.length > 0) {
          setIncomingExcelCommands({ id: `audit-jump-${Date.now()}`, ops });
        }
      } else if (target.module === 'powerpoint' && typeof target.slideIndex === 'number') {
        setIncomingSlidesCommands({
          id: `audit-slide-${Date.now()}`,
          ops: [{ type: 'slides_navigate', direction: 'jump', slideIndex: target.slideIndex }],
        });
      }
      setAuditOpen(false);
      showToast(`Переход: ${issue.title}`);
    },
    [showToast]
  );

  const handleAutoFixAuditIssue = useCallback(
    (issue: SuiteAuditIssue) => {
      if (issue.autoFixId === 'fix-word-typography') {
        const res = applySmartRussianTypography(wordRef.current.html);
        executeAiCommandBatch([{ type: 'word_replace_html', html: res.html }]);
        showToast(`Типографика Word исправлена (правок: ${res.changes}).`);
        window.setTimeout(() => runSuiteAuditNow(), 120);
      } else if (issue.autoFixId === 'fix-word-pii') {
        const res = redactPiiLocal(wordRef.current.html);
        executeAiCommandBatch([{ type: 'word_replace_html', html: res.output }]);
        showToast(
          `Персональные данные замаскированы (тел.: ${res.stats.phones}, email: ${res.stats.emails}, карт: ${res.stats.cards}).`
        );
        window.setTimeout(() => runSuiteAuditNow(), 120);
      }
    },
    [executeAiCommandBatch, runSuiteAuditNow, showToast]
  );

  const handleExecuteVoiceAction = useCallback(
    (result: VoiceParseResult) => {
      setLastVoiceResult(result);
      const timeLabel = new Date().toLocaleTimeString('ru-RU', { hour: '2-digit', minute: '2-digit' });
      const spokenPhrase = result.rawPhrase;
      if (spokenPhrase) {
        setVoiceHistory((prev) => [
          {
            id: `vh-${Date.now()}-${Math.random().toString(36).slice(2, 5)}`,
            phrase: spokenPhrase,
            feedback: result.feedbackText,
            time: timeLabel,
          },
          ...prev.slice(0, 11),
        ]);
      }

      const action = result.action;

      switch (action.type) {
        case 'switch_module':
          if (action.module === 'files') {
            setSection('files');
          } else {
            setSection('office');
            setOfficeMode(action.module);
          }
          showToast(result.feedbackText);
          break;

        case 'switch_theme':
          if (action.theme === 'dark') {
            setDarkChrome(true);
            try {
              window.localStorage.setItem('omnioffice_dark_chrome', '1');
            } catch {}
          } else if (action.theme === 'light') {
            setDarkChrome(false);
            try {
              window.localStorage.setItem('omnioffice_dark_chrome', '0');
            } catch {}
          } else {
            toggleDarkChrome();
          }
          showToast(result.feedbackText);
          break;

        case 'toggle_focus':
          setFocusMode((prev) => (action.enter !== undefined ? action.enter : !prev));
          showToast(result.feedbackText);
          break;

        case 'toggle_fullscreen':
          if (officeMode === 'powerpoint') {
            setIncomingSlidesCommands({
              id: `voice-fs-${Date.now()}`,
              ops: [{ type: 'slides_present', enter: action.enter !== false }],
            });
          } else {
            if (!document.fullscreenElement) {
              document.documentElement.requestFullscreen().catch(() => {});
            } else {
              document.exitFullscreen().catch(() => {});
            }
          }
          showToast(result.feedbackText);
          break;

        case 'open_modal':
          if (action.modal === 'pro') setProToolkitOpen(true);
          else if (action.modal === 'palette') setCommandPaletteOpen(true);
          else if (action.modal === 'ai') setAiPanelOpen(true);
          else if (action.modal === 'templates') setTemplateGalleryOpen(true);
          else if (action.modal === 'voice') setVoiceModalOpen(true);
          else if (action.modal === 'library') setLibraryOpen(true);
          else if (action.modal === 'audit') handleOpenSuiteAudit();
          showToast(result.feedbackText);
          break;

        case 'close_modals':
          setProToolkitOpen(false);
          setCommandPaletteOpen(false);
          setTemplateGalleryOpen(false);
          setVoiceModalOpen(false);
          setLibraryOpen(false);
          setAuditOpen(false);
          setDocxPreviewOpen(false);
          setDiagramStudioOpen(false);
          setSyncHubOpen(false);
          setSpellcheckOpen(false);
          setFocusMode(false);
          showToast('Все открытые окна закрыты.');
          break;

        case 'word_dictate':
          setOfficeMode('word');
          setSection('office');
          setIncomingWordAppend({
            id: `voice-dict-${Date.now()}`,
            html: action.formattedHtml,
          });
          showToast(`Надиктовано в Word: «${action.text.slice(0, 40)}»`);
          break;

        case 'speak_text':
          setIsSpeakingTts(true);
          speakVoiceText(action.text, {
            onEnd: () => setIsSpeakingTts(false),
            onError: () => setIsSpeakingTts(false),
          });
          showToast(result.feedbackText);
          break;

        case 'stop_speaking':
          stopSpeaking();
          setIsSpeakingTts(false);
          showToast('Озвучивание текста остановлено.');
          break;

        case 'word_format':
          setOfficeMode('word');
          setSection('office');
          setIncomingWordCommands({
            id: `voice-wf-${Date.now()}`,
            ops: [{ type: 'word_format', format: action.format }],
          });
          showToast(result.feedbackText);
          break;

        case 'word_insert_table': {
          setOfficeMode('word');
          setSection('office');
          const r = action.rows || 3;
          const c = action.cols || 3;
          const headCols = Array.from({ length: c }, (_, i) => `<th>Колонка ${i + 1}</th>`).join('');
          const bodyRows = Array.from({ length: Math.max(1, r - 1) }, (_, ri) =>
            `<tr>${Array.from({ length: c }, (_, ci) => `<td>Ячейка ${ri + 1}.${ci + 1}</td>`).join('')}</tr>`
          ).join('');
          const tableHtml = `<table border="1"><thead><tr>${headCols}</tr></thead><tbody>${bodyRows}</tbody></table>`;
          setIncomingWordAppend({ id: `voice-tbl-${Date.now()}`, html: tableHtml });
          showToast(`Таблица ${r}×${c} вставлена в Word.`);
          break;
        }

        case 'word_insert_template':
          setOfficeMode('word');
          setSection('office');
          if (action.template === 'invoice') {
            const inv = buildRussianInvoiceHtml({
              invoiceNumber: `СЧ-${Date.now().toString().slice(-4)}`,
              dateStr: new Date().toLocaleDateString('ru-RU'),
              supplier: 'ООО «ОмниОфис Технологии» (ИНН 7701234567)',
              customer: 'ПАО «Корпоративный Заказчик»',
              vatRate: 20,
              vatMode: 'included',
              items: [
                { name: 'Лицензия OmniOffice Pro Enterprise', qty: 10, unit: 'шт', price: 15000 },
                { name: 'Внедрение и настройка локального узла', qty: 1, unit: 'усл', price: 50000 },
              ],
            });
            setIncomingWordAppend({ id: `voice-inv-${Date.now()}`, html: inv.html });
            showToast('Бухгалтерский счёт с НДС вставлен в Word.');
          } else if (action.template === 'toc') {
            const tocRes = numberHeadingsAndBuildToc(wordRef.current.html);
            executeAiCommandBatch([{ type: 'word_replace_html', html: tocRes.html }]);
            showToast(`Авто-оглавление сформировано (${tocRes.headingsCount} разделов).`);
          } else if (action.template === 'watermark') {
            executeAiCommandBatch([
              { type: 'word_set_header_footer', watermarkText: action.arg || 'КОНФИДЕНЦИАЛЬНО' },
            ]);
          }
          break;

        case 'word_command':
          setOfficeMode('word');
          setSection('office');
          if (action.action === 'undo') {
            setIncomingWordCommands({
              id: `voice-undo-${Date.now()}`,
              ops: [{ type: 'word_command', action: 'undo' }],
            });
            showToast('Последняя правка в Word отменена.');
          } else if (action.action === 'select_all') {
            setIncomingWordCommands({
              id: `voice-sel-${Date.now()}`,
              ops: [{ type: 'word_command', action: 'select_all' }],
            });
            showToast('Весь текст документа Word выделен.');
          } else if (action.action === 'clear') {
            executeAiCommandBatch([{ type: 'word_replace_html', html: '<p></p>' }]);
          } else if (action.action === 'copy') {
            if (navigator.clipboard) {
              navigator.clipboard.writeText(wordRef.current.plainText || '').catch(() => {});
            }
            showToast('Текст скопирован в буфер обмена.');
          }
          break;

        case 'excel_select_cell':
          setOfficeMode('excel');
          setSection('office');
          setIncomingExcelCommands({
            id: `voice-ecell-${Date.now()}`,
            ops: [{ type: 'excel_select_cell', cell: action.cell }],
          });
          showToast(result.feedbackText);
          break;

        case 'excel_set_cell_value':
          setOfficeMode('excel');
          setSection('office');
          setIncomingExcelCommands({
            id: `voice-ec-${Date.now()}`,
            ops: [{ type: 'excel_set_active_cell', value: action.value, cell: action.cell }],
          });
          showToast(result.feedbackText);
          break;

        case 'excel_insert_formula':
          setOfficeMode('excel');
          setSection('office');
          setIncomingExcelCommands({
            id: `voice-ef-${Date.now()}`,
            ops: [{ type: 'excel_set_active_cell', value: action.formula }],
          });
          showToast(result.feedbackText);
          break;

        case 'excel_sheet_action':
          setOfficeMode('excel');
          setSection('office');
          if (action.action === 'create') {
            setIncomingExcelCommands({
              id: `voice-es-${Date.now()}`,
              ops: [
                {
                  type: 'excel_add_sheet',
                  name: action.sheetName,
                  rows: [
                    ['Статья', 'Сумма (₽)'],
                    ['Доходы', '100000'],
                    ['Расходы', '45000'],
                    ['Итого чистая прибыль', '=B2-B3'],
                  ],
                },
              ],
            });
            showToast(result.feedbackText);
          } else if (action.action === 'select') {
            setIncomingExcelCommands({
              id: `voice-esel-${Date.now()}`,
              ops: [{ type: 'excel_select_sheet', sheetName: action.sheetName }],
            });
            showToast(result.feedbackText);
          } else if (action.action === 'delete') {
            setIncomingExcelCommands({
              id: `voice-edel-${Date.now()}`,
              ops: [{ type: 'excel_delete_sheet', sheetName: action.sheetName }],
            });
            showToast(result.feedbackText);
          }
          break;

        case 'excel_show_chart':
          setOfficeMode('excel');
          setSection('office');
          setIncomingExcelCommands({
            id: `voice-echart-${Date.now()}`,
            ops: [{ type: 'excel_open_chart', chartType: action.chartType }],
          });
          showToast(result.feedbackText);
          break;

        case 'slides_navigate':
          setOfficeMode('powerpoint');
          setSection('office');
          setIncomingSlidesCommands({
            id: `voice-sn-${Date.now()}`,
            ops: [
              {
                type: 'slides_navigate',
                direction: action.direction,
                slideIndex: action.slideIndex,
              },
            ],
          });
          showToast(result.feedbackText);
          break;

        case 'slides_add':
          setOfficeMode('powerpoint');
          setSection('office');
          setIncomingSlidesCommands({
            id: `voice-sa-${Date.now()}`,
            ops: [
              {
                type: 'slides_add_slide',
                title: action.title || 'Новый слайд',
                body: '• Тезис 1\n• Тезис 2\n• Тезис 3',
                layout:
                  action.layout === 'kpi'
                    ? 'metrics'
                    : action.layout === 'two-column' || action.layout === 'matrix'
                      ? 'two-col'
                      : action.layout,
                notes: 'Заметки докладчика для презентации',
              },
            ],
          });
          showToast(result.feedbackText);
          break;

        case 'slides_theme':
          setOfficeMode('powerpoint');
          setSection('office');
          setIncomingSlidesCommands({
            id: `voice-st-${Date.now()}`,
            ops: [
              {
                type: 'slides_set_theme',
                themeId: action.themeId as 'executive' | 'midnight' | 'emerald' | 'crimson' | 'paper' | 'blueprint',
              },
            ],
          });
          showToast(result.feedbackText);
          break;

        case 'ai_prompt':
          setAiPanelOpen(true);
          triggerAiPrompt(officeMode, action.prompt);
          showToast(`Передано ИИ: «${action.prompt.slice(0, 36)}…»`);
          break;
      }
    },
    [
      officeMode,
      showToast,
      toggleDarkChrome,
      executeAiCommandBatch,
      triggerAiPrompt,
      handleOpenSuiteAudit,
    ]
  );

  // Keep latest live context & executor in refs so Web Speech API session never reads stale closures
  useEffect(() => {
    voiceContextRef.current = getLiveVoiceContext();
    executeVoiceActionRef.current = handleExecuteVoiceAction;
  }, [getLiveVoiceContext, handleExecuteVoiceAction]);

  const handleChangeVoiceEngineMode = useCallback(
    (mode: VoiceEngineMode) => {
      if (isVoiceListening) {
        voiceSessionRef.current?.stop();
        whisperSessionRef.current?.cancel();
        setIsVoiceListening(false);
      }
      setVoiceEngineMode(mode);
      saveVoiceEngineMode(mode);
      showToast(
        mode === 'whisper'
          ? 'Включён локальный оффлайн-движок Whisper (WASM/ONNX).'
          : 'Включён браузерный голосовой движок Web Speech API.'
      );
    },
    [isVoiceListening, showToast]
  );

  const handleWarmupWhisper = useCallback(() => {
    void ensureWhisperPipeline(whisperModelId, (p) => setWhisperProgress(p))
      .then(() => {
        showToast(`Оффлайн-модель ${whisperModelId.replace('Xenova/', '')} готова в локальном кэше.`);
      })
      .catch((err) => {
        const msg = err instanceof Error ? err.message : 'Не удалось загрузить модель Whisper.';
        setWhisperProgress({ status: 'error', progress: 0, message: msg });
        showToast(msg);
      });
  }, [whisperModelId, showToast]);

  const handleToggleVoiceListening = useCallback(() => {
    if (voiceEngineMode === 'whisper') {
      if (isVoiceListening) {
        setIsVoiceListening(false);
        const session = whisperSessionRef.current;
        if (!session) return;
        showToast('Оффлайн Whisper расшифровывает запись...');
        void session
          .stopAndTranscribe()
          .then((text) => {
            if (text) {
              setLastVoiceTranscript(text);
              const res = parseVoiceCommand(text, voiceContextRef.current);
              executeVoiceActionRef.current(res);
            } else {
              showToast('Речь не распознана — попробуйте говорить чуть ближе к микрофону.');
            }
          })
          .catch((err) => {
            const msg = err instanceof Error ? err.message : 'Ошибка оффлайн-распознавания Whisper.';
            setWhisperProgress({ status: 'error', progress: 0, message: msg });
            showToast(msg);
          });
        return;
      }

      const session = createOfflineWhisperSession({
        modelId: whisperModelId,
        language: 'russian',
        onProgress: (p) => setWhisperProgress(p),
      });
      whisperSessionRef.current = session;
      void session
        .start()
        .then(() => {
          setIsVoiceListening(true);
          showToast('Запись для оффлайн Whisper началась. Нажмите микрофон ещё раз для распознавания.');
        })
        .catch((err) => {
          setIsVoiceListening(false);
          const msg = err instanceof Error ? err.message : 'Не удалось запустить микрофон для Whisper.';
          setWhisperProgress({ status: 'error', progress: 0, message: msg });
          showToast(msg);
        });
      return;
    }

    if (isVoiceListening) {
      voiceSessionRef.current?.stop();
      setIsVoiceListening(false);
      showToast('Голосовое управление выключено.');
      return;
    }

    if (!isSpeechRecognitionSupported()) {
      setVoiceModalOpen(true);
      showToast('Открыт центр голосовых команд (ручной режим или выберите Оффлайн Whisper).');
      return;
    }

    if (!voiceSessionRef.current) {
      voiceSessionRef.current = createSpeechRecognitionSession({
        onStart: () => setIsVoiceListening(true),
        onInterim: (text) => setLastVoiceTranscript(text),
        onFinal: (text) => {
          setLastVoiceTranscript(text);
          const res = parseVoiceCommand(text, voiceContextRef.current);
          executeVoiceActionRef.current(res);
        },
        onError: (err) => {
          setIsVoiceListening(false);
          showToast(err);
        },
        onEnd: () => setIsVoiceListening(false),
      });
    }

    voiceSessionRef.current?.start();
    setIsVoiceListening(true);
    showToast('Голосовое управление включено. Слушаю команду (Alt+V)...');
  }, [isVoiceListening, showToast, voiceEngineMode, whisperModelId]);

  // Silent optional Google auth restoration in background (never blocks UI)
  useEffect(() => {
    const unsubscribe = initAuth(
      (signedInUser, token) => {
        setUser(signedInUser);
        setAccessToken(token);
      },
      () => {
        setUser(null);
        setAccessToken(null);
      }
    );
    return unsubscribe;
  }, []);

  const handleDriveAuthFailure = useCallback(
    (message: string) => {
      clearCachedToken();
      setAccessToken(null);
      showToast(message);
    },
    [showToast]
  );

  const fetchDriveDirectory = useCallback(
    async (tokenToUse: string) => {
      setIsLoadingDrive(true);
      try {
        const list = await listDriveFiles(tokenToUse, {
          folderId: null,
          onlyOmniCoreHint: false,
        });
        setDriveFiles(list);
      } catch (err) {
        if (err instanceof DriveAuthError) {
          handleDriveAuthFailure(err.message);
        } else {
          showToast(err instanceof Error ? err.message : 'Не удалось загрузить файлы Google Диска.');
        }
      } finally {
        setIsLoadingDrive(false);
      }
    },
    [handleDriveAuthFailure, showToast]
  );

  useEffect(() => {
    if (!accessToken) return;
    void fetchDriveDirectory(accessToken);
  }, [accessToken, fetchDriveDirectory]);

  const handleLoginDrive = async () => {
    setIsLoggingIn(true);
    try {
      const result = await googleSignIn();
      if (result) {
        setUser(result.user);
        setAccessToken(result.accessToken);
        setSection('files');
        showToast('Google Диск подключён. Теперь можно сохранить документы и Rust-код в папку OmniOffice.');
      }
    } catch {
      showToast('Вход через Google отменён или заблокирован браузером.');
    } finally {
      setIsLoggingIn(false);
    }
  };

  const handleLogoutDrive = async () => {
    await logout();
    setUser(null);
    setAccessToken(null);
    setDriveFiles([]);
    showToast('Google Диск отключён. Локальная работа продолжается.');
  };

  const handleDownloadOmniOfficeZip = async () => {
    try {
      const zip = new JSZip();
      const folder = zip.folder('OmniOffice');
      if (!folder) return;

      const docxBlob = await buildRichDocxBlob(wordRef.current.title, wordRef.current.html);
      const xlsxBlob = await buildXlsxBlob(excelRef.current.sheets);
      const pptxBlob = await buildPptxBlob(slidesRef.current.slides);

      folder.file(`${wordRef.current.title || 'Документ'}.docx`, docxBlob);
      folder.file(`${excelRef.current.title || 'Таблица'}.xlsx`, xlsxBlob);
      folder.file(`${slidesRef.current.title || 'Презентация'}.pptx`, pptxBlob);
      if (excelRef.current.csv) {
        folder.file(`${excelRef.current.title || 'Таблица'}.csv`, excelRef.current.csv);
      }

      const archive = await zip.generateAsync({ type: 'blob' });
      downloadBlob(archive, 'OmniOffice_Documents.zip', 'application/zip');
      showToast('Архив документов OmniOffice_Documents.zip (.docx + .xlsx + .pptx) скачан.');
    } catch (err) {
      showToast(err instanceof Error ? err.message : 'Ошибка создания ZIP-архива.');
    }
  };

  const handleOpenRawBytesInOffice = useCallback(
    async (fileName: string, bytes: Uint8Array) => {
      const lower = fileName.toLowerCase();
      const sliceBuffer = bytes.buffer.slice(
        bytes.byteOffset,
        bytes.byteOffset + bytes.byteLength
      ) as ArrayBuffer;

      try {
        if (lower.endsWith('.docx')) {
          let richHtml: string;
          try {
            richHtml = await parseDocxToRichHtml(sliceBuffer);
          } catch {
            const rustText = await parseDocxViaRust(bytes);
            richHtml = plainTextToRichHtml(rustText || '');
          }
          setIncomingWord({
            id: `${fileName}-${Date.now()}`,
            title: fileName,
            content: richHtml,
          });
          setOfficeMode('word');
        } else if (lower.endsWith('.xlsx')) {
          const rustSheets = await parseXlsxViaRust(bytes);
          const sheets =
            rustSheets && rustSheets.length > 0
              ? rustSheets
              : await parseXlsxBuffer(sliceBuffer);
          setIncomingExcel({
            id: `${fileName}-${Date.now()}`,
            title: fileName,
            sheets,
          });
          setOfficeMode('excel');
        } else if (lower.endsWith('.pptx')) {
          const rustSlides = await parsePptxViaRust(bytes);
          const slides: SlideDocumentItem[] =
            rustSlides && rustSlides.length > 0
              ? rustSlides.map((s, idx) => ({
                  id: `rust-sl-${Date.now()}-${idx}`,
                  title: s.title,
                  subtitle: s.subtitle,
                  body: s.body,
                  notes: '',
                  layout: idx === 0 ? 'title' : 'bullets',
                  transition: 'fade',
                }))
              : await parsePptxBuffer(sliceBuffer);
          setIncomingSlides({
            id: `${fileName}-${Date.now()}`,
            title: fileName,
            slides,
          });
          setOfficeMode('powerpoint');
        } else if (lower.endsWith('.csv')) {
          const text = new TextDecoder('utf-8').decode(bytes);
          setIncomingExcel({
            id: `${fileName}-${Date.now()}`,
            title: fileName.replace(/\.csv$/i, '.xlsx'),
            sheets: [{ id: `csv-${Date.now()}`, name: 'CSV', grid: parseCsvToGrid(text) }],
          });
          setOfficeMode('excel');
        } else {
          const text = new TextDecoder('utf-8').decode(bytes);
          setIncomingWord({
            id: `${fileName}-${Date.now()}`,
            title: fileName,
            content: plainTextToRichHtml(text),
          });
          setOfficeMode('word');
        }
        setSection('office');
        showToast(`Открыт документ «${fileName}».`);
      } catch (err) {
        showToast(err instanceof Error ? err.message : `Не удалось открыть «${fileName}».`);
      }
    },
    [showToast]
  );

  // Desktop Tauri v2 OS File Association launch (double-click .docx/.xlsx/.pptx/.omnioffice)
  useEffect(() => {
    let cancelled = false;
    void getNativeLaunchFilePath().then(async (launchPath) => {
      if (cancelled || !launchPath) return;
      try {
        const bytes = await readDocumentFromPathNative(launchPath);
        const fileName = launchPath.split(/[\\/]/).pop() || 'document';
        if (fileName.toLowerCase().endsWith('.omnioffice') || fileName.toLowerCase().endsWith('.json')) {
          const file = new File([bytes.slice()], fileName, { type: 'application/json' });
          await handleRestoreWorkspaceBackup(file);
        } else {
          await handleOpenRawBytesInOffice(fileName, bytes);
        }
      } catch (err) {
        if (!cancelled) {
          showToast(err instanceof Error ? `Не удалось открыть файл ОС: ${err.message}` : 'Ошибка открытия файла.');
        }
      }
    });
    return () => {
      cancelled = true;
    };
  }, [handleOpenRawBytesInOffice, handleRestoreWorkspaceBackup, showToast]);

  const handleOpenDriveFileInOffice = async (file: DriveFileItem) => {
    if (!accessToken) {
      showToast('Сначала подключите Google Диск.');
      return;
    }
    const lower = file.name.toLowerCase();
    try {
      if (lower.endsWith('.xlsx') || file.mimeType.includes('spreadsheet')) {
        const buf = await downloadDriveFileBuffer(accessToken, file.id);
        await handleOpenRawBytesInOffice(
          file.name.endsWith('.xlsx') ? file.name : `${file.name}.xlsx`,
          new Uint8Array(buf)
        );
      } else if (lower.endsWith('.pptx') || file.mimeType.includes('presentation')) {
        const buf = await downloadDriveFileBuffer(accessToken, file.id);
        await handleOpenRawBytesInOffice(
          file.name.endsWith('.pptx') ? file.name : `${file.name}.pptx`,
          new Uint8Array(buf)
        );
      } else if (lower.endsWith('.docx')) {
        const buf = await downloadDriveFileBuffer(accessToken, file.id);
        await handleOpenRawBytesInOffice(file.name, new Uint8Array(buf));
      } else {
        const loaded = await readDriveFileContent(accessToken, file);
        setIncomingWord({
          id: `${file.id}-${Date.now()}`,
          title: file.name.endsWith('.docx') ? file.name : `${file.name}.docx`,
          content: plainTextToRichHtml(loaded.content),
        });
        setOfficeMode('word');
        setSection('office');
        showToast(`Документ «${file.name}» открыт в OmniWord.`);
      }
    } catch (err) {
      if (err instanceof DriveAuthError) {
        handleDriveAuthFailure(err.message);
      } else {
        showToast(err instanceof Error ? err.message : 'Не удалось открыть файл с Google Диска.');
      }
    }
  };

  const handleRequestSaveOmniOfficeFolderToDrive = () => {
    if (!accessToken) {
      setSection('files');
      showToast('Нажмите «Подключить Google Диск», чтобы сохранить файлы и Rust-код в папку OmniOffice.');
      return;
    }
    setPendingConfirm({
      type: 'save-omnioffice-folder',
      title: 'Сохранить документы и Rust-код в папку «OmniOffice» на Google Диске?',
      description:
        'Будет создана (или обновлена) папка «OmniOffice» в корне вашего Google Диска со всеми отформатированными документами и полным исходным кодом Windows/Android на Rust.',
      details: [
        'Папка: Мой диск / OmniOffice',
        `Word: ${wordRef.current.title}.docx`,
        `Excel: ${excelRef.current.title}.xlsx`,
        `PowerPoint: ${slidesRef.current.title}.pptx`,
        'Исходный код Rust + Tauri v2: OmniOffice_Rust_Win_Android.zip',
      ],
      confirmLabel: 'Сохранить на Google Диск',
      variant: 'primary',
    });
  };

  const handleRequestDeleteDriveFile = (file: DriveFileItem) => {
    setPendingConfirm({
      type: 'delete-drive-file',
      title: `Удалить файл «${file.name}» с Google Диска?`,
      description: 'Файл будет удалён из вашего Google Диска.',
      details: [`Файл: ${file.name}`],
      confirmLabel: 'Удалить',
      variant: 'danger',
      fileToDelete: file,
    });
  };

  const handleConfirmAction = async () => {
    if (!pendingConfirm || !accessToken) return;
    setIsConfirmBusy(true);
    try {
      if (pendingConfirm.type === 'save-omnioffice-folder') {
        const docxBlob = await buildRichDocxBlob(wordRef.current.title, wordRef.current.html);
        const xlsxBlob = await buildXlsxBlob(excelRef.current.sheets);
        const pptxBlob = await buildPptxBlob(slidesRef.current.slides);
        let sourceZipBlob: Blob | null = null;
        try {
          const srcRes = await fetch('/api/download-source-zip');
          if (srcRes.ok) sourceZipBlob = await srcRes.blob();
        } catch {
          sourceZipBlob = null;
        }

        const result = await saveBundleToOmniOfficeFolder(accessToken, [
          {
            name: `${wordRef.current.title}.docx`,
            content: docxBlob,
            uploadMimeType:
              'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
            targetMimeType:
              'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
          },
          {
            name: `${excelRef.current.title}.xlsx`,
            content: xlsxBlob,
            uploadMimeType:
              'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            targetMimeType:
              'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
          },
          {
            name: `${slidesRef.current.title}.pptx`,
            content: pptxBlob,
            uploadMimeType:
              'application/vnd.openxmlformats-officedocument.presentationml.presentation',
            targetMimeType:
              'application/vnd.openxmlformats-officedocument.presentationml.presentation',
          },
          ...(sourceZipBlob
            ? [
                {
                  name: 'OmniOffice_Rust_Win_Android.zip',
                  content: sourceZipBlob,
                  uploadMimeType: 'application/zip',
                  targetMimeType: 'application/zip',
                },
              ]
            : []),
        ]);

        showToast(
          `${result.folderCreated ? 'Создана папка «OmniOffice» и сохранены' : 'Обновлены в папке «OmniOffice»'} ${result.savedFiles.length} файлов (включая Rust-проект).`
        );
        await fetchDriveDirectory(accessToken);
      } else if (pendingConfirm.type === 'delete-drive-file' && pendingConfirm.fileToDelete) {
        const target = pendingConfirm.fileToDelete;
        await deleteDriveFile(accessToken, target.id);
        setDriveFiles((prev) => prev.filter((f) => f.id !== target.id));
        showToast(`Файл «${target.name}» удалён.`);
      }
      setPendingConfirm(null);
    } catch (err) {
      if (err instanceof DriveAuthError) {
        handleDriveAuthFailure(err.message);
      } else {
        showToast(err instanceof Error ? err.message : 'Ошибка операции Google Диска.');
      }
      setPendingConfirm(null);
    } finally {
      setIsConfirmBusy(false);
    }
  };

  const commandActions: CommandPaletteAction[] = useMemo(() => {
    return [
      {
        id: 'go-word',
        label: `Word: ${wordRef.current.title}.docx`,
        category: 'Документы',
        onExecute: () => {
          setOfficeMode('word');
          setSection('office');
        },
      },
      {
        id: 'go-excel',
        label: `Excel: ${excelRef.current.title}.xlsx`,
        category: 'Документы',
        onExecute: () => {
          setOfficeMode('excel');
          setSection('office');
        },
      },
      {
        id: 'go-slides',
        label: `PowerPoint: ${slidesRef.current.title}.pptx`,
        category: 'Документы',
        onExecute: () => {
          setOfficeMode('powerpoint');
          setSection('office');
        },
      },
      {
        id: 'open-ai-copilot',
        label: 'ИИ Copilot: Команды к документам / Gemini Free / Студия (Ctrl+Shift+A)',
        category: 'ИИ',
        onExecute: () => setAiPanelOpen((v) => !v),
      },
      {
        id: 'open-pro-toolkit',
        label: 'Центр Pro-инструментов OmniOffice (20 функций Word / Excel / Slides)',
        category: 'Инструменты',
        onExecute: () => setProToolkitOpen(true),
      },
      {
        id: 'open-voice-control',
        label: 'Голосовое управление OmniOffice (20 фич, диктовка, чтение вслух) [Alt+V]',
        category: 'Голос',
        shortcut: 'Alt+V',
        onExecute: () => setVoiceModalOpen(true),
      },
      {
        id: 'open-doc-library',
        label: 'Мои документы — библиотека и переключение проектов',
        category: 'Проекты',
        shortcut: 'Ctrl+O',
        onExecute: () => setLibraryOpen(true),
      },
      {
        id: 'open-suite-audit',
        label: 'Проверка пакета: аудит Word, формул Excel и слайдов PowerPoint',
        category: 'Качество',
        onExecute: handleOpenSuiteAudit,
      },
      {
        id: 'open-diagram-studio',
        label: 'Студия векторных схем и блок-схем BPMN (Visio / SVG)',
        category: 'Инструменты',
        onExecute: () => setDiagramStudioOpen(true),
      },
      {
        id: 'open-spellcheck',
        label: 'Оффлайн-орфография RU + EN (Hunspell / nspell)',
        category: 'Качество',
        onExecute: () => setSpellcheckOpen(true),
      },
      {
        id: 'open-docx-preview',
        label: 'Точный постраничный предпросмотр .docx (docx-preview)',
        category: 'Документы',
        onExecute: () => setDocxPreviewOpen(true),
      },
      {
        id: 'open-sync-hub',
        label: 'Синхронизация без Google: QR Wi-Fi (телефон ↔ ПК) и WebDAV',
        category: 'Облако',
        onExecute: () => setSyncHubOpen(true),
      },
      {
        id: 'toggle-focus-mode',
        label: focusMode ? 'Выйти из режима фокуса (Zen Mode)' : 'Включить режим фокуса (Zen Mode)',
        category: 'Вид',
        shortcut: 'Ctrl+Shift+F',
        onExecute: () => setFocusMode((v) => !v),
      },
      {
        id: 'open-templates',
        label: 'Галерея готовых шаблонов (Word / Excel / PowerPoint)',
        category: 'Шаблоны',
        onExecute: () => setTemplateGalleryOpen(true),
      },
      {
        id: 'download-docs-zip',
        label: 'Скачать все документы одним архивом (.docx + .xlsx + .pptx)',
        category: 'Экспорт',
        onExecute: () => void handleDownloadOmniOfficeZip(),
      },
      {
        id: 'backup-workspace-json',
        label: 'Экспорт резервной копии всего пакета (.omnioffice.json)',
        category: 'Бэкап',
        onExecute: handleExportWorkspaceBackup,
      },
      {
        id: 'restore-workspace-json',
        label: 'Восстановить рабочее пространство из .omnioffice.json',
        category: 'Бэкап',
        onExecute: () => backupFileInputRef.current?.click(),
      },
      {
        id: 'toggle-dark-chrome',
        label: darkChrome ? 'Переключить на светлую тему MS Office' : 'Переключить на тёмную тему MS Office',
        category: 'Вид',
        onExecute: toggleDarkChrome,
      },
      {
        id: 'go-files',
        label: 'Файлы, сборка Windows (.exe) / Android (.apk) на Rust и Google Диск',
        category: 'Приложение',
        onExecute: () => setSection('files'),
      },
      {
        id: 'download-rust',
        label: 'Скачать нативный Rust-проект (OmniOffice_Rust_Win_Android.zip)',
        category: 'Сборка',
        onExecute: () => {
          window.location.href = '/api/download-source-zip';
        },
      },
      {
        id: 'save-drive',
        label: 'Сохранить документы + Rust-код в папку OmniOffice на Google Диске',
        category: 'Облако',
        onExecute: handleRequestSaveOmniOfficeFolderToDrive,
      },
      {
        id: 'show-shortcuts',
        label: 'Горячие клавиши MS Office (Ctrl+/)',
        category: 'Справка',
        onExecute: () => setShortcutsOpen(true),
      },
    ];
  }, [
    accessToken,
    commandPaletteOpen,
    darkChrome,
    focusMode,
    handleExportWorkspaceBackup,
    handleOpenSuiteAudit,
    toggleDarkChrome,
  ]);

  const searchWorkspaceDocuments = useCallback((rawQuery: string): CrossDocSearchHit[] => {
    const q = rawQuery.trim();
    if (q.length < 2) return [];
    const hits: CrossDocSearchHit[] = [];
    const seen = new Set<string>();

    // 1. MiniSearch full-text + fuzzy index across Word, Excel sheets, and Slides
    const entries: SearchableDocumentEntry[] = [
      {
        id: 'ms-word-doc',
        module: 'word',
        title: wordRef.current.title || 'Документ Word',
        content: wordRef.current.plainText || '',
      },
      ...excelRef.current.sheets.map((sheet) => ({
        id: `ms-excel-${sheet.id}`,
        module: 'excel' as const,
        title: `Лист «${sheet.name}» (${excelRef.current.title})`,
        content: Object.entries(sheet.grid)
          .map(([cell, val]) => `${cell} ${val}`)
          .join(' '),
      })),
      ...slidesRef.current.slides.map((sl, idx) => ({
        id: `ms-slide-${sl.id}`,
        module: 'powerpoint' as const,
        title: `Слайд ${idx + 1}: ${sl.title}`,
        content: `${sl.subtitle || ''} ${sl.body || ''} ${sl.notes || ''}`,
      })),
    ];

    const miniResults = createGlobalSearchIndex(entries).search(q, 8);
    for (const hit of miniResults) {
      const targetMode = hit.module === 'excel' ? 'excel' : hit.module === 'powerpoint' ? 'powerpoint' : 'word';
      seen.add(hit.id);
      hits.push({
        id: hit.id,
        mode: targetMode,
        title: hit.title,
        snippet: hit.snippet || 'Найдено индексом MiniSearch',
        onOpen: () => {
          setSection('office');
          setOfficeMode(targetMode);
        },
      });
    }

    // 2. Direct cell-level Excel coordinate hits (exact value lookup)
    const lowerQ = q.toLowerCase();
    for (const sheet of excelRef.current.sheets) {
      for (const [cellRef, rawVal] of Object.entries(sheet.grid)) {
        if (String(rawVal).toLowerCase().includes(lowerQ)) {
          const hitId = `doc-hit-excel-${sheet.id}-${cellRef}`;
          if (!seen.has(hitId)) {
            seen.add(hitId);
            hits.push({
              id: hitId,
              mode: 'excel',
              title: `${sheet.name} • ячейка ${cellRef}`,
              snippet: String(rawVal).slice(0, 96),
              onOpen: () => {
                setSection('office');
                setOfficeMode('excel');
              },
            });
          }
          if (hits.length >= 10) break;
        }
      }
      if (hits.length >= 10) break;
    }

    return hits.slice(0, 8);
  }, []);

  const getSemanticChunks = useCallback((): SemanticInputChunk[] => {
    const chunks: SemanticInputChunk[] = [];
    const wordText = (wordRef.current.plainText || '').trim();
    if (wordText) {
      chunks.push({
        id: 'sem-word-doc',
        module: 'word',
        title: wordRef.current.title || 'Документ Word',
        text: wordText.slice(0, 2400),
      });
    }
    for (const sheet of excelRef.current.sheets) {
      const sheetText = Object.entries(sheet.grid)
        .slice(0, 120)
        .map(([cell, val]) => `${cell}: ${val}`)
        .join('; ');
      if (sheetText.trim()) {
        chunks.push({
          id: `sem-excel-${sheet.id}`,
          module: 'excel',
          title: `Таблица «${sheet.name}» (${excelRef.current.title})`,
          text: sheetText,
        });
      }
    }
    for (let idx = 0; idx < slidesRef.current.slides.length; idx++) {
      const sl = slidesRef.current.slides[idx];
      const slideText = `${sl.subtitle || ''}\n${sl.body || ''}\n${sl.notes || ''}`.trim();
      if (slideText) {
        chunks.push({
          id: `sem-slide-${sl.id}`,
          module: 'powerpoint',
          title: `Слайд ${idx + 1}: ${sl.title}`,
          text: slideText.slice(0, 1400),
        });
      }
    }
    return chunks;
  }, []);

  const activeMeta = MODE_META[officeMode];

  return (
    <div
      className={`min-h-screen flex flex-col transition-colors ${
        darkChrome ? 'bg-[#0F172A] text-[#F1F5F9]' : 'bg-[#F3F4F6] text-[#1E2430]'
      }`}
    >
      <input
        ref={backupFileInputRef}
        type="file"
        accept=".json,.omnioffice.json"
        className="hidden"
        onChange={(e) => {
          const f = e.target.files?.[0];
          if (f) void handleRestoreWorkspaceBackup(f);
          e.target.value = '';
        }}
      />

      {/* Focus / Zen Mode Floating Exit Control */}
      {focusMode && (
        <button
          type="button"
          onClick={() => setFocusMode(false)}
          className="no-print fixed right-4 top-2.5 z-40 inline-flex items-center gap-1.5 rounded-full border border-[#CBD5E1] dark:border-[#334155] bg-white/95 dark:bg-[#1E293B]/95 px-3 py-1 text-xs font-semibold text-[#1E2430] dark:text-[#F1F5F9] shadow-md backdrop-blur-md hover:bg-[#F1F5F9] dark:hover:bg-[#334155]"
          title="Выйти из режима фокуса (Esc или Ctrl+Shift+F)"
        >
          <Minimize2 className="h-3.5 w-3.5 text-[#185ABD] dark:text-[#60A5FA]" aria-hidden="true" />
          <span>Выйти из фокуса</span>
          <kbd className="rounded border border-[#CBD5E1] dark:border-[#475569] px-1 font-mono text-[10px] text-[#64748B] dark:text-[#94A3B8]">
            Esc
          </kbd>
        </button>
      )}

      {/* Clean 3-Zone Native Top Bar (Hidden in Focus Mode) */}
      <header
        className={`no-print sticky top-0 z-30 h-11 items-center justify-between gap-4 border-b px-4 transition-colors ${
          focusMode ? 'hidden' : 'flex'
        } ${
          darkChrome
            ? 'border-[#334155] bg-[#1E293B] text-[#F8FAFC]'
            : 'border-[#D8DDE6] bg-white text-[#1E2430]'
        }`}
      >
        <button
          type="button"
          onClick={() => setSection('office')}
          className={`font-display text-sm font-bold tracking-tight whitespace-nowrap shrink-0 ${
            darkChrome ? 'text-white' : 'text-[#1E2430]'
          }`}
        >
          OmniOffice
        </button>

        <nav
          aria-label="Навигация приложения"
          className={`hidden md:flex items-center gap-6 text-xs font-medium ${
            darkChrome ? 'text-[#CBD5E1]' : 'text-[#475569]'
          }`}
        >
          <button
            type="button"
            onClick={() => setSection('office')}
            className={`hover:text-[#3B82F6] hover:underline underline-offset-4 transition-colors whitespace-nowrap shrink-0 ${
              section === 'office'
                ? darkChrome
                  ? 'font-semibold text-[#60A5FA]'
                  : 'font-semibold text-[#185ABD]'
                : ''
            }`}
          >
            Офис
          </button>
          <button
            type="button"
            onClick={() => setSection('files')}
            className={`hover:text-[#3B82F6] hover:underline underline-offset-4 transition-colors whitespace-nowrap shrink-0 ${
              section === 'files'
                ? darkChrome
                  ? 'font-semibold text-[#60A5FA]'
                  : 'font-semibold text-[#185ABD]'
                : ''
            }`}
          >
            Файлы и Сборка (Rust)
          </button>
          <button
            type="button"
            onClick={() => setCommandPaletteOpen(true)}
            className="hover:text-[#3B82F6] hover:underline underline-offset-4 transition-colors whitespace-nowrap shrink-0"
          >
            Поиск Ctrl+K
          </button>
          {accessToken && user ? (
            <button
              type="button"
              onClick={handleLogoutDrive}
              className="hover:text-[#3B82F6] hover:underline underline-offset-4 transition-colors whitespace-nowrap shrink-0"
            >
              Диск: {user.email?.split('@')[0] || 'Подключён'} (Выйти)
            </button>
          ) : (
            <button
              type="button"
              onClick={() => setSection('files')}
              className="hover:text-[#3B82F6] hover:underline underline-offset-4 transition-colors whitespace-nowrap shrink-0"
            >
              Google Диск
            </button>
          )}
        </nav>

        <div className="flex items-center gap-2 shrink-0">
          <button
            type="button"
            onClick={() => setCommandPaletteOpen(true)}
            aria-label="Поиск по документам и командам"
            title="Поиск по документам и командам (Ctrl+K)"
            className={`md:hidden inline-flex h-7 w-7 items-center justify-center rounded border transition-colors ${
              darkChrome
                ? 'border-[#475569] bg-[#0F172A] text-[#CBD5E1] hover:bg-[#334155]'
                : 'border-[#D8DDE6] bg-[#F8FAFC] text-[#475569] hover:bg-[#E2E8F0]'
            }`}
          >
            <Search className="h-3.5 w-3.5" aria-hidden="true" />
          </button>
          <button
            type="button"
            onClick={toggleDarkChrome}
            aria-label={darkChrome ? 'Светлая тема интерфейса' : 'Тёмная тема интерфейса'}
            title={darkChrome ? 'Переключить на светлую тему MS Office' : 'Переключить на тёмную тему MS Office'}
            className={`inline-flex h-7 w-7 items-center justify-center rounded border transition-colors ${
              darkChrome
                ? 'border-[#475569] bg-[#0F172A] text-[#FACC15] hover:bg-[#334155]'
                : 'border-[#D8DDE6] bg-[#F8FAFC] text-[#475569] hover:bg-[#E2E8F0]'
            }`}
          >
            {darkChrome ? <Sun className="h-3.5 w-3.5" aria-hidden="true" /> : <Moon className="h-3.5 w-3.5" aria-hidden="true" />}
          </button>
          <a
            href="/api/download-source-zip"
            download="OmniOffice_Rust_Win_Android.zip"
            className="inline-flex items-center gap-1.5 rounded bg-[#185ABD] px-3 py-1.5 text-xs font-semibold text-white transition-colors hover:bg-[#144A9C] whitespace-nowrap shrink-0"
          >
            <Download className="h-3.5 w-3.5" aria-hidden="true" />
            <span>Rust-код (.zip)</span>
          </a>
        </div>
      </header>

      {/* Toast Notification */}
      {toastMessage && (
        <div
          role="status"
          className="no-print border-b border-[#BFDBFE] bg-[#EFF6FF] px-4 py-2 text-xs text-[#1E3A8A] dark:border-[#334155] dark:bg-[#1E293B] dark:text-[#93C5FD]"
        >
          <div className="flex items-center justify-between gap-3">
            <div className="flex items-center gap-2">
              <CheckCircle2 className="h-4 w-4 shrink-0 text-[#185ABD] dark:text-[#60A5FA]" aria-hidden="true" />
              <span>{toastMessage}</span>
            </div>
            <button
              type="button"
              onClick={() => setToastMessage(null)}
              aria-label="Закрыть уведомление"
              className="rounded p-1 hover:bg-[#DBEAFE] dark:hover:bg-[#334155]"
            >
              <X className="h-3.5 w-3.5" />
            </button>
          </div>
        </div>
      )}

      {/* Main Edge-to-Edge Workspace */}
      <main className="flex-1 flex flex-col min-h-0 pb-16 md:pb-0">
        {section === 'office' ? (
          <div className="flex flex-1 flex-col min-h-0">
            {/* Colored MS Office MDI Application Switcher Bar (Hidden in Focus Mode) */}
            {!focusMode && (
              <div
                className={`no-print flex flex-wrap items-center justify-between gap-2 px-3 py-1.5 text-white transition-colors ${activeMeta.barBg}`}
              >
                <div className="flex items-center gap-1 overflow-x-auto">
                  {(
                    [
                      { id: 'word', label: 'Word', ext: '.docx', icon: FileText },
                      { id: 'excel', label: 'Excel', ext: '.xlsx', icon: FileSpreadsheet },
                      { id: 'powerpoint', label: 'PowerPoint', ext: '.pptx', icon: Presentation },
                    ] as const
                  ).map(({ id, label, ext, icon: Icon }) => {
                    const isActive = officeMode === id;
                    return (
                      <button
                        key={id}
                        type="button"
                        onClick={() => setOfficeMode(id)}
                        className={`inline-flex items-center gap-1.5 rounded px-2.5 py-1 text-xs font-semibold transition-colors whitespace-nowrap ${
                          isActive
                            ? `bg-white ${MODE_META[id].activeTabText} shadow-xs`
                            : 'text-white/90 hover:bg-white/15'
                        }`}
                      >
                        <Icon className="h-3.5 w-3.5" aria-hidden="true" />
                        <span>{label}</span>
                        <span className="hidden sm:inline opacity-70 text-[10px] font-normal">
                          {ext}
                        </span>
                      </button>
                    );
                  })}
                </div>

                <div className="flex items-center gap-1.5 text-xs max-w-full overflow-x-auto pb-0.5 sm:pb-0">
                  <button
                    type="button"
                    onClick={() => setAiPanelOpen((v) => !v)}
                    className={`inline-flex items-center gap-1 rounded px-2.5 py-1 font-semibold transition-colors whitespace-nowrap shrink-0 ${
                      aiPanelOpen
                        ? 'bg-white text-[#185ABD] shadow-xs'
                        : 'bg-white/20 text-white hover:bg-white/30'
                    }`}
                    title="Встроенный ИИ Copilot: прямые команды к документу, ИИ-Студия (28), Gemini Free (Ctrl+Shift+A)"
                  >
                    <Bot className="h-3.5 w-3.5" aria-hidden="true" />
                    <span>ИИ Copilot</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => setLibraryOpen(true)}
                    className="inline-flex items-center gap-1 rounded bg-white/15 px-2.5 py-1 font-semibold text-white hover:bg-white/25 whitespace-nowrap shrink-0"
                    title="Мои документы — библиотека и переключение сохранённых проектов (Ctrl+O)"
                  >
                    <FolderKanban className="h-3.5 w-3.5" aria-hidden="true" />
                    <span>Документы</span>
                    {libraryEntries.length > 0 && (
                      <span className="font-mono text-[10px] opacity-85 tabular-nums">
                        ({libraryEntries.length})
                      </span>
                    )}
                  </button>
                  <button
                    type="button"
                    onClick={handleOpenSuiteAudit}
                    className="inline-flex items-center gap-1 rounded bg-white/15 px-2.5 py-1 font-semibold text-white hover:bg-white/25 whitespace-nowrap shrink-0"
                    title="Единая проверка пакета: аудит Word, формул Excel и слайдов PowerPoint"
                  >
                    <ShieldCheck className="h-3.5 w-3.5" aria-hidden="true" />
                    <span className="hidden lg:inline">Проверка</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => setProToolkitOpen(true)}
                    className="inline-flex items-center gap-1 rounded bg-white/15 px-2.5 py-1 font-semibold text-white hover:bg-white/25 whitespace-nowrap shrink-0"
                    title="20 топовых Pro-инструментов: Счёт+НДС, Авто-TOC, Кредит, ABC-анализ, Аудит формул, Линтер слайдов, Снимки"
                  >
                    <Sparkles className="h-3.5 w-3.5" aria-hidden="true" />
                    <span>Pro (20)</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => setVoiceModalOpen(true)}
                    className={`inline-flex items-center gap-1 rounded px-2.5 py-1 font-semibold text-white whitespace-nowrap shrink-0 transition-all ${
                      isVoiceListening
                        ? 'bg-[#DC2626] text-white shadow-xs ring-2 ring-white/60'
                        : 'bg-white/15 hover:bg-white/25'
                    }`}
                    title="Голосовое управление (20 команд + Оффлайн Whisper WASM/ONNX) [Alt+V]"
                  >
                    <Mic className="h-3.5 w-3.5" aria-hidden="true" />
                    <span>Голос (20)</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => setDiagramStudioOpen(true)}
                    className="inline-flex items-center gap-1 rounded bg-white/15 px-2.5 py-1 font-semibold text-white hover:bg-white/25 whitespace-nowrap shrink-0"
                    title="Студия векторных схем и блок-схем BPMN (вставка SVG в Word и PowerPoint)"
                  >
                    <GitBranch className="h-3.5 w-3.5" aria-hidden="true" />
                    <span>Схемы</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => setSpellcheckOpen(true)}
                    className="inline-flex items-center gap-1 rounded bg-white/15 px-2.5 py-1 font-semibold text-white hover:bg-white/25 whitespace-nowrap shrink-0"
                    title="Оффлайн-проверка орфографии RU + EN (Hunspell / nspell)"
                  >
                    <SpellCheck2 className="h-3.5 w-3.5" aria-hidden="true" />
                    <span className="hidden lg:inline">Орфография</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => setDocxPreviewOpen(true)}
                    className="inline-flex items-center gap-1 rounded bg-white/15 px-2.5 py-1 font-semibold text-white hover:bg-white/25 whitespace-nowrap shrink-0"
                    title="Точный постраничный предпросмотр .docx (docx-preview)"
                  >
                    <Eye className="h-3.5 w-3.5" aria-hidden="true" />
                    <span className="hidden lg:inline">.docx Вид</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => setSyncHubOpen(true)}
                    className="inline-flex items-center gap-1 rounded bg-white/15 px-2.5 py-1 font-semibold text-white hover:bg-white/25 whitespace-nowrap shrink-0"
                    title="Синхронизация без Google: QR Wi-Fi (телефон ↔ ПК) и WebDAV (Nextcloud / Яндекс.Диск)"
                  >
                    <QrCode className="h-3.5 w-3.5" aria-hidden="true" />
                    <span>QR / DAV</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => setTemplateGalleryOpen(true)}
                    className="hidden sm:inline-flex items-center gap-1 rounded bg-white/15 px-2 py-1 font-medium text-white hover:bg-white/25 whitespace-nowrap"
                    title="Открыть галерею готовых шаблонов Word, Excel и PowerPoint"
                  >
                    <LayoutTemplate className="h-3.5 w-3.5" aria-hidden="true" />
                    <span className="hidden xl:inline">Шаблоны</span>
                  </button>
                  <button
                    type="button"
                    onClick={handleExportWorkspaceBackup}
                    className="hidden sm:inline-flex items-center gap-1 rounded bg-white/15 px-2 py-1 font-medium text-white hover:bg-white/25 whitespace-nowrap"
                    title="Сохранить полную резервную копию всех 3 редакторов (.omnioffice.json)"
                  >
                    <HardDriveDownload className="h-3.5 w-3.5" aria-hidden="true" />
                    <span className="hidden xl:inline">Бэкап</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => backupFileInputRef.current?.click()}
                    className="hidden sm:inline-flex items-center gap-1 rounded bg-white/15 px-2 py-1 font-medium text-white hover:bg-white/25 whitespace-nowrap"
                    title="Восстановить Word + Excel + PowerPoint из файла .omnioffice.json"
                  >
                    <HardDriveUpload className="h-3.5 w-3.5" aria-hidden="true" />
                    <span className="hidden xl:inline">Восстановить</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => void handleDownloadOmniOfficeZip()}
                    className="hidden md:inline-flex items-center gap-1 rounded bg-white/15 px-2.5 py-1 font-medium text-white hover:bg-white/25 whitespace-nowrap"
                    title="Скачать Word + Excel + PowerPoint в одном ZIP-архиве"
                  >
                    <FileArchive className="h-3.5 w-3.5" aria-hidden="true" />
                    <span className="hidden 2xl:inline">Все (.zip)</span>
                  </button>
                  <button
                    type="button"
                    onClick={handleRequestSaveOmniOfficeFolderToDrive}
                    className="hidden lg:inline-flex items-center gap-1 rounded bg-white/15 px-2 py-1 font-medium text-white hover:bg-white/25 whitespace-nowrap"
                    title="Опциональное сохранение в папку Мой диск / OmniOffice"
                  >
                    <CloudUpload className="h-3.5 w-3.5" aria-hidden="true" />
                    <span className="hidden 2xl:inline">{accessToken ? 'В Google Диск' : 'Диск'}</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => setFocusMode(true)}
                    className="hidden sm:inline-flex items-center gap-1 rounded bg-white/15 px-2 py-1 font-medium text-white hover:bg-white/25"
                    aria-label="Включить режим фокуса"
                    title="Режим фокуса / Zen Mode (Ctrl+Shift+F)"
                  >
                    <Maximize2 className="h-3.5 w-3.5" aria-hidden="true" />
                  </button>
                  <button
                    type="button"
                    onClick={() => setShortcutsOpen(true)}
                    className="hidden sm:inline-flex items-center gap-1 rounded bg-white/15 px-2 py-1 font-medium text-white hover:bg-white/25"
                    aria-label="Горячие клавиши MS Office"
                    title="Горячие клавиши (Ctrl+/)"
                  >
                    <Keyboard className="h-3.5 w-3.5" aria-hidden="true" />
                  </button>
                </div>
              </div>
            )}

            {/* Keep all 3 rich editors mounted so switching tabs is instant and preserves Undo history */}
            <div className={officeMode === 'word' ? 'flex-1 flex flex-col min-h-0' : 'hidden'}>
              <OmniWordEditor
                incomingDoc={incomingWord}
                onConsumeIncoming={() => setIncomingWord(null)}
                incomingAppendHtml={incomingWordAppend}
                onConsumeAppendHtml={() => setIncomingWordAppend(null)}
                incomingCommands={incomingWordCommands}
                onConsumeCommands={() => setIncomingWordCommands(null)}
                onOpenProToolkit={() => setProToolkitOpen(true)}
                darkChrome={darkChrome}
                onAskAiAboutSelection={(selectedText) =>
                  triggerAiPrompt(
                    'word',
                    `Улучши стиль, проверь ошибки и сделай этот фрагмент более выразительным (верни готовый чистый HTML):\n\n«${selectedText}»`
                  )
                }
                onChangeState={handleWordStateChange}
                onNotify={showToast}
              />
            </div>

            <div className={officeMode === 'excel' ? 'flex-1 flex flex-col min-h-0' : 'hidden'}>
              <OmniExcelEditor
                incomingWorkbook={incomingExcel}
                onConsumeIncoming={() => setIncomingExcel(null)}
                incomingFormula={incomingExcelFormula}
                onConsumeFormula={() => setIncomingExcelFormula(null)}
                incomingTableRows={incomingExcelTable}
                onConsumeTableRows={() => setIncomingExcelTable(null)}
                incomingCommands={incomingExcelCommands}
                onConsumeCommands={() => setIncomingExcelCommands(null)}
                onOpenProToolkit={() => setProToolkitOpen(true)}
                onAskAiAboutCell={(prompt) => triggerAiPrompt('excel', prompt)}
                onSendTableToWord={handleSendTableToWord}
                onSendKpiToSlides={handleSendKpiToSlides}
                onSendChartImageToSlides={(pngDataUrl, chartTitle) => {
                  setIncomingSlideAppend({
                    id: `excel-chart-${Date.now()}`,
                    slide: {
                      id: `sl-chart-${Date.now()}`,
                      title: chartTitle,
                      subtitle: 'Интерактивный график Chart.js из OmniExcel',
                      body: '• Построено на основе расчётных данных книги OmniExcel\n• Экспортировано в высоком разрешении PNG для показа и .pptx',
                      notes: `График «${chartTitle}» создан движком Chart.js в OmniExcel.`,
                      layout: 'bullets',
                      transition: 'fade',
                      imageDataUrl: pngDataUrl,
                    },
                  });
                  setOfficeMode('powerpoint');
                  setSection('office');
                  showToast('График Chart.js вставлен на новый слайд PowerPoint.');
                }}
                onChangeState={handleExcelStateChange}
                onNotify={showToast}
              />
            </div>

            <div
              className={officeMode === 'powerpoint' ? 'flex-1 flex flex-col min-h-0' : 'hidden'}
            >
              <OmniSlidesEditor
                incomingDeck={incomingSlides}
                onConsumeIncoming={() => setIncomingSlides(null)}
                incomingAppendSlide={incomingSlideAppend}
                onConsumeAppendSlide={() => setIncomingSlideAppend(null)}
                incomingCommands={incomingSlidesCommands}
                onConsumeCommands={() => setIncomingSlidesCommands(null)}
                onOpenProToolkit={() => setProToolkitOpen(true)}
                onAskAiForDeck={(topic) =>
                  triggerAiPrompt(
                    'powerpoint',
                    `Создай презентацию из 4 слайдов на тему «${topic}» и верни ТОЛЬКО валидный JSON-массив объектов [{"title","subtitle","body","layout","notes"}]. Используй макеты: 1) "title", 2) "metrics" (строки вида Значение | Подпись), 3) "timeline" (строки вида Этап | Описание), 4) "chart" (строки вида Категория | Число).`
                  )
                }
                onChangeState={handleSlidesStateChange}
                onNotify={showToast}
              />
            </div>
          </div>
        ) : (
          <NativeFilesHubView
            onOpenNativeBytes={(name, bytes) => void handleOpenRawBytesInOffice(name, bytes)}
            onDownloadWorkspaceZip={() => void handleDownloadOmniOfficeZip()}
            onSaveToGoogleDrive={handleRequestSaveOmniOfficeFolderToDrive}
            hasDriveToken={Boolean(accessToken)}
            onSignInDrive={() => void handleLoginDrive()}
            isSigningIn={isLoggingIn}
            driveFiles={driveFiles}
            isLoadingDrive={isLoadingDrive}
            onRefreshDrive={() => {
              if (accessToken) void fetchDriveDirectory(accessToken);
            }}
            onOpenDriveFileInOffice={(f) => void handleOpenDriveFileInOffice(f)}
            onDeleteDriveFile={handleRequestDeleteDriveFile}
            onBackToOffice={() => setSection('office')}
            onNotify={showToast}
          />
        )}
      </main>

      {/* Native Android / Mobile Bottom Navigation Bar */}
      <nav
        aria-label="Мобильная навигация OmniOffice"
        className={`no-print md:hidden fixed bottom-0 inset-x-0 z-30 grid h-14 grid-cols-4 border-t text-[11px] font-medium transition-colors ${
          darkChrome
            ? 'border-[#334155] bg-[#1E293B] text-[#CBD5E1]'
            : 'border-[#D8DDE6] bg-white text-[#525C6E]'
        }`}
      >
        <button
          type="button"
          onClick={() => {
            setOfficeMode('word');
            setSection('office');
          }}
          className={`flex flex-col items-center justify-center gap-0.5 min-h-[44px] ${
            section === 'office' && officeMode === 'word'
              ? 'text-[#185ABD] dark:text-[#60A5FA] font-semibold'
              : 'text-[#525C6E] dark:text-[#94A3B8]'
          }`}
        >
          <FileText className="h-4 w-4" aria-hidden="true" />
          <span>Word</span>
        </button>
        <button
          type="button"
          onClick={() => {
            setOfficeMode('excel');
            setSection('office');
          }}
          className={`flex flex-col items-center justify-center gap-0.5 min-h-[44px] ${
            section === 'office' && officeMode === 'excel'
              ? 'text-[#107C41] dark:text-[#34D399] font-semibold'
              : 'text-[#525C6E] dark:text-[#94A3B8]'
          }`}
        >
          <FileSpreadsheet className="h-4 w-4" aria-hidden="true" />
          <span>Excel</span>
        </button>
        <button
          type="button"
          onClick={() => {
            setOfficeMode('powerpoint');
            setSection('office');
          }}
          className={`flex flex-col items-center justify-center gap-0.5 min-h-[44px] ${
            section === 'office' && officeMode === 'powerpoint'
              ? 'text-[#C43E1C] dark:text-[#FB923C] font-semibold'
              : 'text-[#525C6E] dark:text-[#94A3B8]'
          }`}
        >
          <Presentation className="h-4 w-4" aria-hidden="true" />
          <span>Слайды</span>
        </button>
        <button
          type="button"
          onClick={() => setSection('files')}
          className={`flex flex-col items-center justify-center gap-0.5 min-h-[44px] ${
            section === 'files'
              ? 'text-[#185ABD] dark:text-[#60A5FA] font-semibold'
              : 'text-[#525C6E] dark:text-[#94A3B8]'
          }`}
        >
          <FolderOpen className="h-4 w-4" aria-hidden="true" />
          <span>Файлы</span>
        </button>
      </nav>

      {/* Docked Multi-Provider AI Copilot Panel (Gemini Free Priority / Local AI / Windows AI) */}
      <AiCopilotPanel
        open={aiPanelOpen}
        onClose={() => setAiPanelOpen(false)}
        activeMode={officeMode}
        darkChrome={darkChrome}
        pendingPrompt={pendingAiPrompt}
        onConsumePendingPrompt={() => setPendingAiPrompt(null)}
        getDocumentContext={getActiveDocumentContext}
        getCrossSuiteContext={() => ({
          word: wordRef.current.plainText || wordRef.current.html,
          excel: excelRef.current.csv,
          slides: slidesRef.current.slides
            .map((s, idx) => `Слайд ${idx + 1}: ${s.title}\n${s.subtitle}\n${s.body}`)
            .join('\n\n'),
        })}
        onSwitchMode={(mode) => {
          setOfficeMode(mode);
          setSection('office');
        }}
        onInsertWordHtml={(html) => {
          setIncomingWordAppend({ id: `ai-w-${Date.now()}`, html });
          setOfficeMode('word');
          setSection('office');
        }}
        onInsertExcelFormula={(formula) => {
          setIncomingExcelFormula({ id: `ai-e-${Date.now()}`, formula });
          setOfficeMode('excel');
          setSection('office');
        }}
        onInsertExcelTable={(rows) => {
          setIncomingExcelTable({ id: `ai-etbl-${Date.now()}`, rows });
          setOfficeMode('excel');
          setSection('office');
        }}
        onAppendSlide={(slide) => {
          setIncomingSlideAppend({ id: `ai-s-${Date.now()}`, slide });
          setOfficeMode('powerpoint');
          setSection('office');
        }}
        onLoadSlideDeck={(slides) => {
          setIncomingSlides({
            id: `ai-deck-${Date.now()}`,
            title: slides[0]?.title || 'ИИ_Презентация',
            slides,
          });
          setOfficeMode('powerpoint');
          setSection('office');
        }}
        onExecuteCommandOps={executeAiCommandBatch}
        onUndoLastCommand={undoLastAiCommandBatch}
        canUndoCommand={canUndoAiCommand}
        onNotify={showToast}
      />

      {/* Global Pro Office Toolkit Modal (20 flagship tools) */}
      <ProToolkitModal
        open={proToolkitOpen}
        initialTab={officeMode === 'powerpoint' ? 'slides' : officeMode}
        darkChrome={darkChrome}
        onClose={() => setProToolkitOpen(false)}
        getWordState={() => ({
          title: wordRef.current.title,
          html: wordRef.current.html,
          plainText: wordRef.current.plainText,
        })}
        applyWordHtml={(html, title) =>
          setIncomingWordCommands({
            id: `pro-w-${Date.now()}`,
            ops: [{ type: 'word_replace_html', html, ...(title ? { title } : {}) }],
          })
        }
        appendWordHtml={(html) =>
          setIncomingWordAppend({ id: `pro-wa-${Date.now()}`, html })
        }
        getExcelState={() => ({
          title: excelRef.current.title,
          sheets: excelRef.current.sheets,
        })}
        applyExcelAddSheet={(name, rows) =>
          setIncomingExcelCommands({
            id: `pro-ea-${Date.now()}`,
            ops: [{ type: 'excel_add_sheet', name, rows }],
          })
        }
        applyExcelUpdateActiveGrid={(grid: CellGrid) =>
          setIncomingExcelCommands({
            id: `pro-eu-${Date.now()}`,
            ops: [{ type: 'excel_set_cells', updates: grid }],
          })
        }
        applyFullExcelWorkbook={(title, sheets) =>
          setIncomingExcel({ id: `pro-ewb-${Date.now()}`, title, sheets })
        }
        getSlidesState={() => ({
          title: slidesRef.current.title,
          slides: slidesRef.current.slides,
        })}
        applySlidesAppend={(slide) =>
          setIncomingSlideAppend({ id: `pro-sa-${Date.now()}`, slide })
        }
        applyFullSlidesDeck={(title, slides) =>
          setIncomingSlides({ id: `pro-sd-${Date.now()}`, title, slides })
        }
        onSwitchModule={(mode) => {
          setOfficeMode(mode);
          setSection('office');
        }}
        onNotify={showToast}
      />

      {/* Global Quick Templates Gallery */}
      <TemplateGalleryModal
        open={templateGalleryOpen}
        onClose={() => setTemplateGalleryOpen(false)}
        onApplyWordTemplate={(tpl) => {
          setIncomingWord({ id: `tpl-w-${Date.now()}`, title: tpl.docTitle, content: tpl.html });
          setOfficeMode('word');
          setSection('office');
          showToast(`Загружен шаблон Word «${tpl.title}».`);
        }}
        onApplyExcelTemplate={(tpl) => {
          setIncomingExcel({ id: `tpl-e-${Date.now()}`, title: tpl.workbookTitle, sheets: tpl.sheets });
          setOfficeMode('excel');
          setSection('office');
          showToast(`Загружен шаблон Excel «${tpl.title}».`);
        }}
        onApplySlidesTemplate={(tpl) => {
          setIncomingSlides({ id: `tpl-s-${Date.now()}`, title: tpl.deckTitle, slides: tpl.slides });
          setOfficeMode('powerpoint');
          setSection('office');
          showToast(`Загружен шаблон PowerPoint «${tpl.title}».`);
        }}
      />

      {/* Command Palette (Ctrl+K) */}
      <CommandPaletteModal
        open={commandPaletteOpen}
        onClose={() => setCommandPaletteOpen(false)}
        actions={commandActions}
        searchDocuments={searchWorkspaceDocuments}
        getSemanticChunks={getSemanticChunks}
        onOpenSemanticModule={(mod) => {
          setSection('office');
          setOfficeMode(mod);
        }}
        onNotify={showToast}
      />

      {/* Keyboard Shortcuts Reference (Ctrl+/) */}
      <KeyboardShortcutsModal open={shortcutsOpen} onClose={() => setShortcutsOpen(false)} />

      {/* Explicit Confirmation Modal for Drive Writes/Deletes */}
      {pendingConfirm && (
        <ConfirmDialog
          open={Boolean(pendingConfirm)}
          title={pendingConfirm.title}
          description={pendingConfirm.description}
          details={pendingConfirm.details}
          confirmLabel={pendingConfirm.confirmLabel}
          variant={pendingConfirm.variant}
          isBusy={isConfirmBusy}
          onConfirm={() => void handleConfirmAction()}
          onCancel={() => setPendingConfirm(null)}
        />
      )}

      {/* Multi-Document Local Library Modal (Ctrl+O) */}
      <DocumentLibraryModal
        open={libraryOpen}
        entries={libraryEntries}
        activeModule={officeMode}
        onClose={() => setLibraryOpen(false)}
        onSaveCurrentActive={handleSaveModuleToLibrary}
        onSaveAllThree={handleSaveAllThreeToLibrary}
        onOpenEntry={handleOpenLibraryEntry}
        onTogglePin={(id) => setLibraryEntries((prev) => togglePinEntry(prev, id))}
        onDuplicate={(id) => {
          setLibraryEntries((prev) => duplicateLibraryEntry(prev, id));
          showToast('Копия документа создана в библиотеке.');
        }}
        onDelete={(id) => {
          setLibraryEntries((prev) => deleteLibraryEntry(prev, id));
          showToast('Документ удалён из библиотеки.');
        }}
      />

      {/* Unified Cross-Suite Document Health Inspector */}
      <SuiteAuditModal
        open={auditOpen}
        report={auditReport}
        onClose={() => setAuditOpen(false)}
        onRefresh={runSuiteAuditNow}
        onJumpToIssue={handleJumpToAuditIssue}
        onAutoFixIssue={handleAutoFixAuditIssue}
      />

      {/* Floating Voice Control HUD / Mini Indicator */}
      <VoiceFloatingHud
        isListening={isVoiceListening}
        onToggleListening={handleToggleVoiceListening}
        onOpenModal={() => setVoiceModalOpen(true)}
        lastTranscript={lastVoiceTranscript}
        lastFeedback={lastVoiceResult?.feedbackText}
        isSpeakingTts={isSpeakingTts}
        onStopTts={() => {
          stopSpeaking();
          setIsSpeakingTts(false);
        }}
        isSupported={voiceEngineMode === 'whisper' || isSpeechRecognitionSupported()}
        activeModule={section === 'files' ? 'files' : officeMode}
        aiPanelOpen={aiPanelOpen}
      />

      {/* Voice Control Center Modal (20 Voice Features + Offline Whisper WASM/ONNX) */}
      <VoiceControlModal
        isOpen={voiceModalOpen}
        onClose={() => setVoiceModalOpen(false)}
        isListening={isVoiceListening}
        onToggleListening={handleToggleVoiceListening}
        onExecuteCommand={handleExecuteVoiceAction}
        lastTranscript={lastVoiceTranscript}
        lastResult={lastVoiceResult}
        activeModule={section === 'files' ? 'files' : officeMode}
        isDarkMode={darkChrome}
        voiceContext={getLiveVoiceContext()}
        commandHistory={voiceHistory}
        voiceEngineMode={voiceEngineMode}
        onChangeVoiceEngineMode={handleChangeVoiceEngineMode}
        whisperModelId={whisperModelId}
        onChangeWhisperModelId={setWhisperModelId}
        whisperProgress={whisperProgress}
        onWarmupWhisper={handleWarmupWhisper}
      />

      {/* Pixel-Accurate DOCX Page Preview (docx-preview) */}
      <DocxPreviewModal
        isOpen={docxPreviewOpen}
        onClose={() => setDocxPreviewOpen(false)}
        currentWordTitle={wordRef.current.title}
        currentWordHtml={wordRef.current.html}
        onImportDocxFile={(file) => {
          void file.arrayBuffer().then(async (buf) => {
            await handleOpenRawBytesInOffice(file.name, new Uint8Array(buf));
            setDocxPreviewOpen(false);
          });
        }}
      />

      {/* Vector Diagram & BPMN Flowchart Studio (Visio / Draw.io class) */}
      <DiagramStudioModal
        isOpen={diagramStudioOpen}
        onClose={() => setDiagramStudioOpen(false)}
        onInsertIntoWord={(title, svgDataUrl) => {
          const safeTitle = title.replace(/[<>&"]/g, '');
          const html = `<figure class="my-4"><img src="${svgDataUrl}" alt="${safeTitle}" style="max-width:100%;height:auto;border:1px solid #E2E8F0;border-radius:8px;" /><figcaption style="font-size:12px;color:#64748B;margin-top:4px;">Схема: ${safeTitle}</figcaption></figure>`;
          setIncomingWordAppend({ id: `diag-w-${Date.now()}`, html });
          setOfficeMode('word');
          setSection('office');
          setDiagramStudioOpen(false);
          showToast(`Векторная схема «${title}» вставлена в OmniWord.`);
        }}
        onInsertIntoSlides={(title, svgDataUrl, summaryBullets) => {
          setIncomingSlideAppend({
            id: `diag-s-${Date.now()}`,
            slide: {
              id: `sl-diag-${Date.now()}`,
              title,
              subtitle: 'Векторная схема из OmniOffice Diagram Studio',
              body: summaryBullets || '• Создано в встроенном редакторе схем BPMN/SVG',
              notes: `Векторная схема «${title}».`,
              layout: 'bullets',
              transition: 'fade',
              imageDataUrl: svgDataUrl,
            },
          });
          setOfficeMode('powerpoint');
          setSection('office');
          setDiagramStudioOpen(false);
          showToast(`Векторная схема «${title}» добавлена на новый слайд PowerPoint.`);
        }}
      />

      {/* Offline Hunspell RU + EN Spellcheck Modal (nspell) */}
      <SpellcheckModal
        isOpen={spellcheckOpen}
        onClose={() => setSpellcheckOpen(false)}
        wordHtml={wordRef.current.html}
        wordPlainText={wordRef.current.plainText}
        slidesPlainText={slidesRef.current.slides
          .map((s) => `${s.title} ${s.subtitle} ${s.body} ${s.notes || ''}`)
          .join('\n')}
        onApplyWordHtml={(nextHtml, summary) => {
          executeAiCommandBatch([{ type: 'word_replace_html', html: nextHtml }]);
          showToast(summary);
        }}
      />

      {/* Autonomous Sync Hub without Google (QR Wi-Fi P2P + WebDAV) */}
      <SyncHubModal
        isOpen={syncHubOpen}
        initialRoomCode={initialSyncRoom}
        onClose={() => setSyncHubOpen(false)}
        getWorkspaceSnapshot={(): WorkspaceSyncPayload => ({
          version: '2.1.0',
          exportedAt: new Date().toISOString(),
          word: {
            title: wordRef.current.title,
            html: wordRef.current.html,
          },
          excel: {
            title: excelRef.current.title,
            sheets: excelRef.current.sheets,
          },
          slides: {
            title: slidesRef.current.title,
            slides: slidesRef.current.slides,
          },
        })}
        onApplyWorkspaceSnapshot={(payload, sourceLabel) => {
          const stamp = `sync-${Date.now()}`;
          if (payload.word && typeof payload.word.html === 'string') {
            setIncomingWord({
              id: `${stamp}-w`,
              title: payload.word.title || 'Синхронизированный_Документ',
              content: payload.word.html,
            });
          }
          if (payload.excel && Array.isArray(payload.excel.sheets) && payload.excel.sheets.length > 0) {
            setIncomingExcel({
              id: `${stamp}-e`,
              title: payload.excel.title || 'Синхронизированная_Книга',
              sheets: payload.excel.sheets as ExcelSheetData[],
            });
          }
          if (payload.slides && Array.isArray(payload.slides.slides) && payload.slides.slides.length > 0) {
            setIncomingSlides({
              id: `${stamp}-s`,
              title: payload.slides.title || 'Синхронизированная_Презентация',
              slides: payload.slides.slides as SlideDocumentItem[],
            });
          }
          setSection('office');
          showToast(`Рабочее пространство обновлено из ${sourceLabel}.`);
        }}
        onToast={showToast}
      />
    </div>
  );
}
