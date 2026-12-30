import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import type { User } from 'firebase/auth';
import JSZip from 'jszip';
import {
  Bot,
  CheckCircle2,
  CloudUpload,
  Download,
  FileArchive,
  FileSpreadsheet,
  FileText,
  FolderOpen,
  HardDriveDownload,
  HardDriveUpload,
  Keyboard,
  LayoutTemplate,
  Moon,
  Presentation,
  Sun,
  X,
} from 'lucide-react';
import { AiCopilotPanel } from './components/AiCopilotPanel';
import {
  CommandPaletteModal,
  type CommandPaletteAction,
  type CrossDocSearchHit,
} from './components/CommandPaletteModal';
import { ConfirmDialog } from './components/ConfirmDialog';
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
import { TemplateGalleryModal } from './components/TemplateGalleryModal';
import { clearCachedToken, googleSignIn, initAuth, logout } from './services/googleAuth';
import {
  deleteDriveFile,
  downloadDriveFileBuffer,
  DriveAuthError,
  listDriveFiles,
  readDriveFileContent,
  saveBundleToOmniOfficeFolder,
} from './services/googleDrive';
import { parseDocxViaRust, parsePptxViaRust, parseXlsxViaRust } from './services/nativeBridge';
import {
  checkForGitHubUpdate,
  loadAutoUpdateSettings,
  saveAutoUpdateSettings,
} from './services/autoUpdateService';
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

  // Global Ctrl+K Command Palette, Ctrl+Shift+A AI Copilot & Ctrl+/ Shortcuts
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'k') {
        e.preventDefault();
        setCommandPaletteOpen((open) => !open);
      } else if ((e.ctrlKey || e.metaKey) && e.shiftKey && e.key.toLowerCase() === 'a') {
        e.preventDefault();
        setAiPanelOpen((open) => !open);
      } else if ((e.ctrlKey || e.metaKey) && e.key === '/') {
        e.preventDefault();
        setShortcutsOpen((open) => !open);
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, []);

  const getActiveDocumentContext = useCallback((): string => {
    if (officeMode === 'word') {
      return `Заголовок: ${wordRef.current.title}\n\n${wordRef.current.plainText}`;
    }
    if (officeMode === 'excel') {
      return `Книга: ${excelRef.current.title}\nЛисты: ${excelRef.current.sheets.map((s) => s.name).join(', ')}\n\nCSV активного листа:\n${excelRef.current.csv}`;
    }
    return `Презентация: ${slidesRef.current.title}\nСлайды:\n${slidesRef.current.slides
      .map((s, idx) => `${idx + 1}. ${s.title} — ${s.subtitle}\n${s.body}`)
      .join('\n\n')}`;
  }, [officeMode]);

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
        label: 'ИИ Copilot: Gemini Free Tier / Локальный ИИ / Windows AI (Ctrl+Shift+A)',
        category: 'ИИ',
        onExecute: () => setAiPanelOpen((v) => !v),
      },
      {
        id: 'open-template-gallery',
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
  }, [accessToken, commandPaletteOpen, darkChrome, handleExportWorkspaceBackup, toggleDarkChrome]);

  const searchWorkspaceDocuments = useCallback((rawQuery: string): CrossDocSearchHit[] => {
    const q = rawQuery.trim().toLowerCase();
    if (q.length < 2) return [];
    const hits: CrossDocSearchHit[] = [];

    // 1. Word document
    const wordText = wordRef.current.plainText || '';
    const wordIdx = wordText.toLowerCase().indexOf(q);
    if (wordIdx !== -1 || wordRef.current.title.toLowerCase().includes(q)) {
      const start = Math.max(0, wordIdx - 32);
      const snippet =
        wordIdx !== -1
          ? `…${wordText.slice(start, start + 96).replace(/\s+/g, ' ').trim()}…`
          : 'Совпадение в названии документа';
      hits.push({
        id: 'doc-hit-word',
        mode: 'word',
        title: wordRef.current.title || 'Документ Word',
        snippet,
        onOpen: () => {
          setSection('office');
          setOfficeMode('word');
        },
      });
    }

    // 2. Excel sheets & cells
    for (const sheet of excelRef.current.sheets) {
      let matchedSheet = false;
      for (const [cellRef, rawVal] of Object.entries(sheet.grid)) {
        if (String(rawVal).toLowerCase().includes(q)) {
          hits.push({
            id: `doc-hit-excel-${sheet.id}-${cellRef}`,
            mode: 'excel',
            title: `${sheet.name} • ячейка ${cellRef}`,
            snippet: String(rawVal).slice(0, 96),
            onOpen: () => {
              setSection('office');
              setOfficeMode('excel');
            },
          });
          matchedSheet = true;
          if (hits.length >= 6) break;
        }
      }
      if (!matchedSheet && sheet.name.toLowerCase().includes(q)) {
        hits.push({
          id: `doc-hit-excel-sheet-${sheet.id}`,
          mode: 'excel',
          title: `Лист «${sheet.name}»`,
          snippet: `Книга: ${excelRef.current.title}`,
          onOpen: () => {
            setSection('office');
            setOfficeMode('excel');
          },
        });
      }
      if (hits.length >= 6) break;
    }

    // 3. PowerPoint slides
    slidesRef.current.slides.forEach((sl, idx) => {
      const hay = `${sl.title} ${sl.subtitle} ${sl.body}`.toLowerCase();
      if (hay.includes(q)) {
        hits.push({
          id: `doc-hit-slide-${sl.id}`,
          mode: 'powerpoint',
          title: `Слайд ${idx + 1}: ${sl.title}`,
          snippet: sl.subtitle || sl.body.slice(0, 80).replace(/\n/g, ' · '),
          onOpen: () => {
            setSection('office');
            setOfficeMode('powerpoint');
          },
        });
      }
    });

    return hits.slice(0, 8);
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

      {/* Clean 3-Zone Native Top Bar */}
      <header
        className={`no-print sticky top-0 z-30 flex h-11 items-center justify-between gap-4 border-b px-4 transition-colors ${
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
          className="no-print border-b border-[#BFDBFE] bg-[#EFF6FF] px-4 py-2 text-xs text-[#1E3A8A]"
        >
          <div className="flex items-center justify-between gap-3">
            <div className="flex items-center gap-2">
              <CheckCircle2 className="h-4 w-4 shrink-0 text-[#185ABD]" aria-hidden="true" />
              <span>{toastMessage}</span>
            </div>
            <button
              type="button"
              onClick={() => setToastMessage(null)}
              aria-label="Закрыть уведомление"
              className="rounded p-1 hover:bg-[#DBEAFE]"
            >
              <X className="h-3.5 w-3.5" />
            </button>
          </div>
        </div>
      )}

      {/* Main Edge-to-Edge Workspace */}
      <main className="flex-1 flex flex-col min-h-0">
        {section === 'office' ? (
          <div className="flex flex-1 flex-col min-h-0">
            {/* Colored MS Office MDI Application Switcher Bar */}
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

              <div className="flex items-center gap-1.5 text-xs">
                <button
                  type="button"
                  onClick={() => setAiPanelOpen((v) => !v)}
                  className={`inline-flex items-center gap-1 rounded px-2.5 py-1 font-semibold transition-colors whitespace-nowrap ${
                    aiPanelOpen
                      ? 'bg-white text-[#185ABD] shadow-xs'
                      : 'bg-white/20 text-white hover:bg-white/30'
                  }`}
                  title="Встроенный ИИ Copilot: Gemini Free Tier, Ollama и Windows AI (Ctrl+Shift+A)"
                >
                  <Bot className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>ИИ Copilot</span>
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
                  <span>Все документы (.zip)</span>
                </button>
                <button
                  type="button"
                  onClick={handleRequestSaveOmniOfficeFolderToDrive}
                  className="hidden md:inline-flex items-center gap-1 rounded bg-white/15 px-2.5 py-1 font-medium text-white hover:bg-white/25 whitespace-nowrap"
                  title="Опциональное сохранение в папку Мой диск / OmniOffice"
                >
                  <CloudUpload className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>{accessToken ? 'В Google Диск' : 'Диск'}</span>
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

            {/* Keep all 3 rich editors mounted so switching tabs is instant and preserves Undo history */}
            <div className={officeMode === 'word' ? 'flex-1 flex flex-col min-h-0' : 'hidden'}>
              <OmniWordEditor
                incomingDoc={incomingWord}
                onConsumeIncoming={() => setIncomingWord(null)}
                incomingAppendHtml={incomingWordAppend}
                onConsumeAppendHtml={() => setIncomingWordAppend(null)}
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
              ? 'text-[#185ABD] font-semibold'
              : 'text-[#525C6E]'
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
              ? 'text-[#107C41] font-semibold'
              : 'text-[#525C6E]'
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
              ? 'text-[#C43E1C] font-semibold'
              : 'text-[#525C6E]'
          }`}
        >
          <Presentation className="h-4 w-4" aria-hidden="true" />
          <span>Слайды</span>
        </button>
        <button
          type="button"
          onClick={() => setSection('files')}
          className={`flex flex-col items-center justify-center gap-0.5 min-h-[44px] ${
            section === 'files' ? 'text-[#185ABD] font-semibold' : 'text-[#525C6E]'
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
    </div>
  );
}
