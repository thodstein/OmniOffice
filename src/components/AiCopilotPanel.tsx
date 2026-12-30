import { useEffect, useRef, useState } from 'react';
import {
  Bookmark,
  Bot,
  Check,
  ClipboardCopy,
  Cpu,
  ExternalLink,
  FilePlus2,
  Globe,
  ImagePlus,
  Loader2,
  Mic,
  MicOff,
  Monitor,
  Network,
  Plus,
  RefreshCw,
  Send,
  Settings2,
  Sparkles,
  Trash2,
  Undo2,
  Volume2,
  Wand2,
  X,
  Zap,
} from 'lucide-react';
import { MermaidDiagram, renderMermaidToPngDataUrl } from './MermaidDiagram';
import {
  extractExcelFormulaFromAnswer,
  extractExcelTableFromAnswer,
  extractMermaidFromAnswer,
  extractSlideDeckFromAnswer,
  extractSlideFromAnswer,
  fetchGeminiServerStatus,
  handoffToWindowsCopilotApp,
  loadAiSettings,
  probeLocalAiEngines,
  runAiDocumentCommand,
  runOfficeAiAssistStream,
  runVisionOcrAssist,
  saveAiSettings,
  synthesizeGeminiSpeech,
  transcribeAudioWithGemini,
  type AiChatMessage,
  type AiCopilotSettings,
  type AiProviderId,
} from '../services/aiCopilotService';
import {
  formatCommandSummary,
  type DocumentCommandOp,
} from '../utils/aiDocumentActions';
import {
  getNativeHardwareInfo,
  type NativeHardwareInfo,
  type NativeLocalAiEngineStatus,
} from '../services/nativeBridge';
import type { SlideDocumentItem } from '../utils/openXmlCodecs';
import { AiAgentPlannerCard } from './AiAgentPlannerCard';

interface AiCopilotPanelProps {
  open: boolean;
  onClose: () => void;
  activeMode: 'word' | 'excel' | 'powerpoint';
  darkChrome?: boolean;
  pendingPrompt?: { id: string; prompt: string } | null;
  onConsumePendingPrompt?: () => void;
  getDocumentContext: () => string;
  getCrossSuiteContext?: () => { word: string; excel: string; slides: string };
  onSwitchMode?: (mode: 'word' | 'excel' | 'powerpoint') => void;
  onInsertWordHtml: (html: string) => void;
  onInsertExcelFormula: (formula: string) => void;
  onInsertExcelTable?: (rows: string[][]) => void;
  onAppendSlide: (slide: SlideDocumentItem) => void;
  onLoadSlideDeck?: (slides: SlideDocumentItem[]) => void;
  onExecuteCommandOps?: (ops: DocumentCommandOp[]) => void;
  onUndoLastCommand?: () => boolean;
  canUndoCommand?: boolean;
  onNotify: (msg: string) => void;
}

const QUICK_ACTIONS: Record<
  'word' | 'excel' | 'powerpoint',
  Array<{ id: string; label: string; prompt: string }>
> = {
  word: [
    {
      id: 'improve',
      label: 'Улучшить стиль',
      prompt: 'Перепиши текущий документ в строгом деловом стиле, убери канцеляризмы и улучши читаемость. Верни чистый HTML (h2, p, ul).',
    },
    {
      id: 'summary',
      label: 'Резюме (3 пункта)',
      prompt: 'Составь краткое управленческое резюме документа (3–5 ключевых выводов в виде маркированного списка HTML).',
    },
    {
      id: 'continue',
      label: 'Продолжить текст',
      prompt: 'Логично продолжи текущий документ, добавив следующий содержательный раздел с практическими шагами. Верни HTML.',
    },
    {
      id: 'translate',
      label: 'Перевести на EN',
      prompt: 'Переведи ключевое содержание документа на профессиональный деловой английский язык. Верни HTML.',
    },
    {
      id: 'proofread',
      label: 'Исправить ошибки',
      prompt: 'Проверь орфографию, пунктуацию и стилистику текста. Выпиши список исправлений и исправленный вариант.',
    },
    {
      id: 'table',
      label: 'Таблица рисков',
      prompt: 'На основе документа создай HTML-таблицу рисков (Риск | Вероятность | Влияние | План митигации) с 4 строками.',
    },
  ],
  excel: [
    {
      id: 'formula-sumifs',
      label: 'Формула SUMIFS',
      prompt: 'Напиши рабочую формулу Excel (SUMIFS) для подсчёта суммы столбца C по строкам, где статус в столбце F равен "В бюджете". Первой строкой верни саму формулу начиная с "=".',
    },
    {
      id: 'formula-xlookup',
      label: 'Формула XLOOKUP',
      prompt: 'Напиши рабочую формулу XLOOKUP, чтобы найти фактические расходы (столбец D) для статьи "Разработка Rust/Tauri" из столбца A. Первой строкой верни формулу начиная с "=".',
    },
    {
      id: 'formula-forecast',
      label: 'Прогноз FORECAST',
      prompt: 'Напиши рабочую формулу Excel FORECAST для прогноза факта (D2:D6) при плане 50000 по данным C2:C6. Первой строкой верни формулу начиная с "=".',
    },
    {
      id: 'analyze-sheet',
      label: 'Анализ таблицы',
      prompt: 'Проанализируй текущую таблицу: найди перерасходы, главные статьи бюджета, процент экономии и дай 3 рекомендации.',
    },
    {
      id: 'formula-pmt',
      label: 'Кредит PMT',
      prompt: 'Напиши формулу ежемесячного платежа PMT для кредита 1 000 000 ₽ на 36 месяцев под 16% годовых с округлением до 2 знаков. Первой строкой верни формулу начиная с "=".',
    },
    {
      id: 'gen-table',
      label: 'Создать таблицу (ИИ)',
      prompt: 'Создай Markdown-таблицу бюджета ИТ-проекта (Статья | Категория | План | Факт | Статус) на 6 строк с реалистичными числами без единиц измерения в числовых столбцах.',
    },
  ],
  powerpoint: [
    {
      id: 'gen-deck-4',
      label: 'Презентация (4 слайда)',
      prompt:
        'Создай презентацию из 4 слайдов по теме текущего документа и верни ТОЛЬКО JSON-массив объектов [{"title","subtitle","body","layout","notes"}]. Используй макеты: 1) "title", 2) "metrics" (строки вида Значение | Подпись), 3) "timeline" (строки вида Этап | Описание), 4) "chart" (строки вида Категория | Число).',
    },
    {
      id: 'gen-exec-slide',
      label: 'Слайд с выводами',
      prompt: 'Создай итоговый управленческий слайд по текущей презентации с конкретными решениями и следующими шагами.',
    },
    {
      id: 'gen-risks-slide',
      label: 'Слайд рисков и ROI',
      prompt: 'Создай слайд «Экономический эффект и управление рисками» для текущей презентации.',
    },
    {
      id: 'gen-roadmap-slide',
      label: 'Слайд Дорожная карта',
      prompt: 'Создай слайд «Дорожная карта внедрения Q1–Q4» по теме текущей презентации.',
    },
    {
      id: 'speaker-pitch',
      label: 'Речь докладчика',
      prompt: 'Напиши живой 60-секундный текст выступления докладчика для текущей презентации.',
    },
  ],
};

const PROMPT_LIBRARY_STORAGE_KEY = 'omnioffice_ai_prompts_v1';

interface SavedPromptItem {
  id: string;
  title: string;
  prompt: string;
  builtin?: boolean;
}

const BUILTIN_PROMPT_LIBRARY: SavedPromptItem[] = [
  {
    id: 'preset-contract-audit',
    title: 'Аудит договора / документа',
    prompt: 'Проведи юридический и деловой аудит документа: выдели 5 главных рисков, неясных формулировок и предложи конкретные правки.',
    builtin: true,
  },
  {
    id: 'preset-fin-analysis',
    title: 'Финансовый анализ таблицы',
    prompt: 'Выполни финансовый анализ таблицы: рассчитай отклонения план/факт, долю каждой категории, найди точки экономии и предложи 3 формулы Excel.',
    builtin: true,
  },
  {
    id: 'preset-pitch-deck',
    title: 'Питч-дек (4 слайда JSON)',
    prompt: 'Сформируй питч-дек из 4 слайдов в формате JSON [{"title","subtitle","body","layout","notes"}] с макетами title, metrics, timeline и chart.',
    builtin: true,
  },
  {
    id: 'preset-exec-brief',
    title: 'Резюме для руководителя',
    prompt: 'Подготовь краткую справку для руководителя (Executive Summary): 3 ключевых факта, 2 риска и план действий на неделю. Верни чистый HTML.',
    builtin: true,
  },
  {
    id: 'preset-formula-debug',
    title: 'Проверка формул и ошибок',
    prompt: 'Проверь формулы и расчёты в таблице на ошибки (#DIV/0!, #VALUE!, логические расхождения) и предложи исправленные формулы начиная с "=".',
    builtin: true,
  },
];

function loadCustomPrompts(): SavedPromptItem[] {
  try {
    const raw = localStorage.getItem(PROMPT_LIBRARY_STORAGE_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw) as unknown;
    if (!Array.isArray(parsed)) return [];
    return parsed.filter(
      (p): p is SavedPromptItem =>
        Boolean(p && typeof p === 'object' && typeof (p as SavedPromptItem).title === 'string' && typeof (p as SavedPromptItem).prompt === 'string')
    );
  } catch {
    return [];
  }
}

function textToCleanHtml(raw: string): string {
  const cleaned = raw.replace(/^```(?:html)?\s*/i, '').replace(/```\s*$/i, '').trim();
  if (/<(h[1-3]|p|ul|ol|table|blockquote)\b/i.test(cleaned)) {
    return cleaned;
  }
  return cleaned
    .split(/\n{2,}/)
    .map((block) => `<p>${block.replace(/\n/g, '<br/>')}</p>`)
    .join('');
}

export function AiCopilotPanel({
  open,
  onClose,
  activeMode,
  darkChrome = false,
  pendingPrompt,
  onConsumePendingPrompt,
  getDocumentContext,
  getCrossSuiteContext,
  onSwitchMode,
  onInsertWordHtml,
  onInsertExcelFormula,
  onInsertExcelTable,
  onAppendSlide,
  onLoadSlideDeck,
  onExecuteCommandOps,
  onUndoLastCommand,
  canUndoCommand = false,
  onNotify,
}: AiCopilotPanelProps) {
  const [settings, setSettings] = useState<AiCopilotSettings>(() => loadAiSettings());
  const [panelTab, setPanelTab] = useState<'chat' | 'studio' | 'agent'>('chat');
  const [directCommandMode, setDirectCommandMode] = useState(true);
  const [autoApplyCommands, setAutoApplyCommands] = useState(true);
  const [showSettings, setShowSettings] = useState(false);
  const [showPromptLibrary, setShowPromptLibrary] = useState(false);
  const [customPrompts, setCustomPrompts] = useState<SavedPromptItem[]>(() => loadCustomPrompts());
  const [newPromptTitle, setNewPromptTitle] = useState('');
  const [newPromptBody, setNewPromptBody] = useState('');
  const [studioTone, setStudioTone] = useState<'Деловой' | 'Юридический' | 'Краткий' | 'Маркетинг'>('Деловой');
  const [studioLang, setStudioLang] = useState<'EN' | 'DE' | 'ZH' | 'ES'>('EN');
  const [studioDocKind, setStudioDocKind] = useState<
    'Коммерческое предложение' | 'Договор услуг' | 'Техническое задание' | 'Регламент'
  >('Коммерческое предложение');
  const [studioFormulaDesc, setStudioFormulaDesc] = useState(
    'Посчитать сумму столбца D, где статус в столбце F равен "В бюджете", с защитой IFERROR'
  );
  const [studioMermaidPrompt, setStudioMermaidPrompt] = useState(
    'Схема согласования договора: Заявка → Юрист → Финансист → Подпись директора'
  );
  const [studioResearchQuery, setStudioResearchQuery] = useState(
    'Тренды производительности Rust + Tauri v2 для десктопных и мобильных приложений 2025-2026'
  );
  const [studioMailMergeBrief, setStudioMailMergeBrief] = useState(
    'Персональное коммерческое предложение и акт сверки с полями {{Имя}}, {{Компания}}, {{Сумма}}'
  );
  const [studioMathProblem, setStudioMathProblem] = useState(
    'Рассчитай аннуитетный платёж и переплату по кредиту 2 500 000 ₽ на 60 мес. под 15% годовых с формулой Excel и LaTeX'
  );
  const [studioSqlBrief, setStudioSqlBrief] = useState(
    'Сгруппируй расходы по категории, посчитай сумму и отклонение Факт минус План, отсортируй по убыванию'
  );
  const [studioChannelKind, setStudioChannelKind] = useState<
    'Деловое письмо (Email)' | 'Пост / Сообщение в мессенджер' | 'Служебная записка'
  >('Деловое письмо (Email)');
  const [studioFormula365Brief, setStudioFormula365Brief] = useState(
    'Используй LET и XLOOKUP для поиска факта по статье и расчёта процента отклонения'
  );
  const [useWebSearch, setUseWebSearch] = useState(false);
  const [isRecording, setIsRecording] = useState(false);
  const [ttsBusyId, setTtsBusyId] = useState<string | null>(null);
  const [ttsAudioByMsg, setTtsAudioByMsg] = useState<Record<string, string>>({});
  const visionInputRef = useRef<HTMLInputElement | null>(null);
  const mediaRecorderRef = useRef<MediaRecorder | null>(null);
  const audioChunksRef = useRef<Blob[]>([]);
  const [geminiReady, setGeminiReady] = useState<boolean>(true);
  const [localEngines, setLocalEngines] = useState<NativeLocalAiEngineStatus[]>([]);
  const [hardwareInfo, setHardwareInfo] = useState<NativeHardwareInfo | null>(null);
  const [isProbing, setIsProbing] = useState(false);
  const [input, setInput] = useState('');
  const [isLoading, setIsLoading] = useState(false);
  const [copiedId, setCopiedId] = useState<string | null>(null);
  const [messages, setMessages] = useState<AiChatMessage[]>([
    {
      id: 'welcome-ai',
      role: 'assistant',
      providerLabel: 'Gemini Free Tier · Прямые команды к документам',
      text: 'Пишите прямые указания по документу (например: «замени OmniOffice на АльфаОфис», «в ячейку D7 поставь =SUM(D2:D6)», «перепиши активный слайд как KPI-отчёт») — я выполню правку прямо в редакторе с возможностью отката. Или откройте «ИИ-Студия (28)»!',
    },
  ]);

  const handleSaveCustomPrompt = () => {
    const titleVal = newPromptTitle.trim();
    const promptVal = (newPromptBody.trim() || input.trim());
    if (!titleVal || !promptVal) {
      onNotify('Укажите название и текст промпта для сохранения в библиотеку.');
      return;
    }
    const nextItem: SavedPromptItem = {
      id: `custom-${Date.now()}`,
      title: titleVal,
      prompt: promptVal,
    };
    setCustomPrompts((prev) => {
      const next = [nextItem, ...prev];
      try {
        localStorage.setItem(PROMPT_LIBRARY_STORAGE_KEY, JSON.stringify(next));
      } catch {
        // ignore quota
      }
      return next;
    });
    setNewPromptTitle('');
    setNewPromptBody('');
    onNotify(`Промпт «${titleVal}» сохранён в библиотеку.`);
  };

  const handleDeleteCustomPrompt = (id: string) => {
    setCustomPrompts((prev) => {
      const next = prev.filter((p) => p.id !== id);
      try {
        localStorage.setItem(PROMPT_LIBRARY_STORAGE_KEY, JSON.stringify(next));
      } catch {
        // ignore quota
      }
      return next;
    });
    onNotify('Сохранённый промпт удалён.');
  };

  useEffect(() => {
    if (!open) return;
    void fetchGeminiServerStatus().then((st) => setGeminiReady(st.geminiReady));
    void getNativeHardwareInfo().then((hw) => setHardwareInfo(hw));
  }, [open]);

  const updateSettings = (patch: Partial<AiCopilotSettings>) => {
    setSettings((prev) => {
      const next = { ...prev, ...patch };
      saveAiSettings(next);
      return next;
    });
  };

  const handleProbeLocalEngines = async () => {
    setIsProbing(true);
    try {
      const engines = await probeLocalAiEngines();
      setLocalEngines(engines);
      const found = engines.filter((e) => e.available);
      if (found.length > 0) {
        onNotify(`Найдено локальных ИИ-серверов: ${found.map((f) => f.name).join(', ')}.`);
      } else {
        onNotify('Локальные ИИ-серверы не обнаружены на 127.0.0.1. Активен Gemini Free Tier.');
      }
    } finally {
      setIsProbing(false);
    }
  };

  const handleSend = async (
    promptText?: string,
    actionName = 'chat',
    options?: {
      targetMode?: 'word' | 'excel' | 'powerpoint';
      contextOverride?: string;
      useWebSearch?: boolean;
      forceCommandMode?: boolean;
    }
  ) => {
    const query = (promptText ?? input).trim();
    if (!query || isLoading) return;

    const effectiveMode = options?.targetMode ?? activeMode;
    const effectiveWebSearch = options?.useWebSearch ?? useWebSearch;
    const useCommandAgent =
      options?.forceCommandMode ?? (directCommandMode && !effectiveWebSearch && Boolean(onExecuteCommandOps));
    setPanelTab('chat');

    const streamMsgId = `a-${Date.now()}`;
    const userMsg: AiChatMessage = {
      id: `u-${Date.now()}`,
      role: 'user',
      text: effectiveWebSearch ? `[Поиск в сети] ${query}` : useCommandAgent ? `[Команда] ${query}` : query,
    };
    const placeholderMsg: AiChatMessage = {
      id: streamMsgId,
      role: 'assistant',
      providerLabel: useCommandAgent
        ? `Gemini Agent (${settings.geminiModel}) · выполнение команды...`
        : settings.provider === 'gemini-free'
          ? `Gemini Free Tier (${settings.geminiModel})${effectiveWebSearch ? ' + Поиск' : ''} · стриминг...`
          : settings.provider === 'local-ai'
            ? `Локальный ИИ (${settings.localModel})`
            : `Windows AI (${settings.windowsFoundryModel})`,
      text: '',
    };

    setMessages((prev) => [...prev, userMsg, placeholderMsg]);
    if (!promptText) setInput('');
    setIsLoading(true);

    try {
      const context = options?.contextOverride ?? getDocumentContext();
      const historyPayload = messages
        .filter((m) => m.id !== 'welcome-ai' && m.text.trim())
        .slice(-6)
        .map((m) => ({ role: m.role, text: m.text }));

      if (useCommandAgent) {
        const cross = getCrossSuiteContext?.();
        const cmdRes = await runAiDocumentCommand({
          settings,
          mode: effectiveMode,
          instruction: query,
          documentContext: context,
          crossSuiteContext: cross,
          history: historyPayload,
        });

        const shouldAutoApply = autoApplyCommands && cmdRes.operations.length > 0 && Boolean(onExecuteCommandOps);
        if (shouldAutoApply && onExecuteCommandOps) {
          onExecuteCommandOps(cmdRes.operations);
        }

        setMessages((prev) =>
          prev.map((m) =>
            m.id === streamMsgId
              ? {
                  ...m,
                  text: cmdRes.reply,
                  providerLabel: cmdRes.providerLabel,
                  commandOps: cmdRes.operations,
                  appliedOps: shouldAutoApply,
                }
              : m
          )
        );
        return;
      }

      const result = await runOfficeAiAssistStream({
        settings,
        mode: effectiveMode,
        action: actionName,
        prompt: query,
        documentContext: context,
        history: historyPayload,
        useWebSearch: effectiveWebSearch,
        onDelta: (accText) => {
          setMessages((prev) =>
            prev.map((m) => (m.id === streamMsgId ? { ...m, text: accText } : m))
          );
        },
      });

      const formula =
        effectiveMode === 'excel' ? extractExcelFormulaFromAnswer(result.answer) : undefined;
      const table = extractExcelTableFromAnswer(result.answer);
      const deck =
        effectiveMode === 'powerpoint' ? extractSlideDeckFromAnswer(result.answer) : undefined;
      const slide =
        effectiveMode === 'powerpoint' && !deck ? extractSlideFromAnswer(result.answer) : undefined;
      const mermaidCode = extractMermaidFromAnswer(result.answer);

      setMessages((prev) =>
        prev.map((m) =>
          m.id === streamMsgId
            ? {
                ...m,
                text: result.answer,
                providerLabel: result.providerLabel,
                sources: result.sources,
                extractedFormula: formula,
                extractedTable: table,
                extractedSlide: slide,
                extractedDeck: deck,
                extractedMermaid: mermaidCode,
              }
            : m
        )
      );
    } catch (err) {
      const errMsg = err instanceof Error ? err.message : 'Ошибка обращения к ИИ.';
      setMessages((prev) =>
        prev.map((m) =>
          m.id === streamMsgId
            ? {
                ...m,
                providerLabel: 'Ошибка провайдера',
                text: errMsg,
              }
            : m
        )
      );
      onNotify(errMsg);
    } finally {
      setIsLoading(false);
    }
  };

  const handleVisionOcrUpload = async (file: File) => {
    if (isLoading) return;
    setPanelTab('chat');
    setIsLoading(true);
    const userMsg: AiChatMessage = {
      id: `u-ocr-${Date.now()}`,
      role: 'user',
      text: `📷 Распознать фото/скан «${file.name}» для ${activeMode.toUpperCase()}${input.trim() ? `: ${input.trim()}` : ''}`,
    };
    setMessages((prev) => [...prev, userMsg]);

    try {
      const dataUrl = await new Promise<string>((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = () => resolve(String(reader.result || ''));
        reader.onerror = () => reject(new Error('Не удалось прочитать файл изображения.'));
        reader.readAsDataURL(file);
      });
      const base64 = dataUrl.includes(',') ? dataUrl.split(',')[1] : dataUrl;
      const res = await runVisionOcrAssist({
        imageBase64: base64,
        mimeType: file.type || 'image/png',
        targetMode: activeMode,
        instruction: input.trim() || undefined,
      });
      if (input.trim()) setInput('');
      const table = extractExcelTableFromAnswer(res.answer);
      const slide = activeMode === 'powerpoint' ? extractSlideFromAnswer(res.answer) : undefined;
      const mermaidCode = extractMermaidFromAnswer(res.answer);

      setMessages((prev) => [
        ...prev,
        {
          id: `a-ocr-${Date.now()}`,
          role: 'assistant',
          providerLabel: res.providerLabel,
          text: res.answer,
          extractedTable: table,
          extractedSlide: slide,
          extractedMermaid: mermaidCode,
        },
      ]);
      onNotify(`Изображение «${file.name}» распознано через Gemini Vision OCR.`);
    } catch (err) {
      const errMsg = err instanceof Error ? err.message : 'Ошибка Vision OCR.';
      setMessages((prev) => [
        ...prev,
        { id: `err-ocr-${Date.now()}`, role: 'assistant', providerLabel: 'Ошибка OCR', text: errMsg },
      ]);
      onNotify(errMsg);
    } finally {
      setIsLoading(false);
    }
  };

  const handleToggleVoiceMic = async () => {
    if (isRecording && mediaRecorderRef.current) {
      mediaRecorderRef.current.stop();
      setIsRecording(false);
      return;
    }
    if (!navigator.mediaDevices?.getUserMedia || typeof MediaRecorder === 'undefined') {
      onNotify('Микрофон недоступен в текущей среде браузера.');
      return;
    }
    try {
      const stream = await navigator.mediaDevices.getUserMedia({ audio: true });
      const mimeType = MediaRecorder.isTypeSupported('audio/webm') ? 'audio/webm' : 'audio/mp4';
      const recorder = new MediaRecorder(stream, { mimeType });
      audioChunksRef.current = [];
      recorder.ondataavailable = (ev) => {
        if (ev.data.size > 0) audioChunksRef.current.push(ev.data);
      };
      recorder.onstop = async () => {
        stream.getTracks().forEach((t) => t.stop());
        const blob = new Blob(audioChunksRef.current, { type: mimeType });
        if (blob.size < 200) return;
        setIsLoading(true);
        try {
          const dataUrl = await new Promise<string>((resolve, reject) => {
            const r = new FileReader();
            r.onload = () => resolve(String(r.result || ''));
            r.onerror = () => reject(new Error('Ошибка чтения аудиозаписи.'));
            r.readAsDataURL(blob);
          });
          const audioBase64 = dataUrl.includes(',') ? dataUrl.split(',')[1] : dataUrl;
          const res = await transcribeAudioWithGemini({ audioBase64, mimeType });
          setInput((prev) => (prev ? `${prev} ${res.transcript}` : res.transcript));
          onNotify('Голосовая диктовка расшифрована через Gemini Transcribe.');
        } catch (err) {
          onNotify(err instanceof Error ? err.message : 'Ошибка расшифровки голоса.');
        } finally {
          setIsLoading(false);
        }
      };
      mediaRecorderRef.current = recorder;
      recorder.start();
      setIsRecording(true);
      onNotify('Запись голоса начата. Нажмите кнопку микрофона ещё раз для расшифровки.');
    } catch {
      onNotify('Нет разрешения на доступ к микрофону.');
    }
  };

  const handleSpeakMessage = async (msgId: string, text: string) => {
    setTtsBusyId(msgId);
    try {
      const cleanText = text
        .replace(/```[\s\S]*?```/g, '')
        .replace(/<[^>]+>/g, ' ')
        .trim()
        .slice(0, 1200);
      const res = await synthesizeGeminiSpeech({ text: cleanText || text.slice(0, 800) });
      setTtsAudioByMsg((prev) => ({ ...prev, [msgId]: res.audioDataUrl }));
      onNotify('Нейронная озвучка ответа готова (Gemini TTS).');
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Ошибка синтеза речи.');
    } finally {
      setTtsBusyId(null);
    }
  };

  const launchStudioWorkflow = (
    targetMode: 'word' | 'excel' | 'powerpoint',
    actionId: string,
    prompt: string,
    sourceModule?: 'word' | 'excel' | 'slides',
    extra?: { useWebSearch?: boolean; forceCommandMode?: boolean }
  ) => {
    const cross = getCrossSuiteContext?.();
    const ctx =
      sourceModule && cross
        ? cross[sourceModule]
        : targetMode === 'word' && cross
          ? cross.word
          : targetMode === 'excel' && cross
            ? cross.excel
            : targetMode === 'powerpoint' && cross
              ? cross.slides
              : getDocumentContext();
    if (targetMode !== activeMode) {
      onSwitchMode?.(targetMode);
    }
    void handleSend(prompt, actionId, {
      targetMode,
      contextOverride: ctx,
      useWebSearch: extra?.useWebSearch,
      forceCommandMode: extra?.forceCommandMode ?? false,
    });
  };

  useEffect(() => {
    if (!open || !pendingPrompt) return;
    const promptToRun = pendingPrompt.prompt;
    onConsumePendingPrompt?.();
    void handleSend(promptToRun, 'inline-trigger');
  }, [open, pendingPrompt?.id]);

  const handleWindowsCopilotLaunch = async () => {
    const ctx = getDocumentContext().slice(0, 1500);
    const payload = input.trim()
      ? `${input.trim()}\n\nКонтекст OmniOffice (${activeMode.toUpperCase()}):\n${ctx}`
      : `Помоги с документом OmniOffice (${activeMode.toUpperCase()}):\n${ctx}`;
    const msg = await handoffToWindowsCopilotApp(payload);
    onNotify(msg);
  };

  if (!open) return null;

  const providerTabs: Array<{ id: AiProviderId; label: string; icon: typeof Sparkles }> = [
    { id: 'gemini-free', label: 'Gemini Free', icon: Sparkles },
    { id: 'local-ai', label: 'Локальный ИИ', icon: Cpu },
    { id: 'windows-copilot', label: 'Windows AI', icon: Monitor },
  ];

  const modeTitle =
    activeMode === 'word'
      ? 'OmniWord ИИ'
      : activeMode === 'excel'
        ? 'OmniExcel ИИ'
        : 'OmniSlides ИИ';

  return (
    <aside
      aria-label="Панель ИИ Copilot OmniOffice"
      className={`no-print fixed right-0 top-11 bottom-14 md:bottom-0 z-40 flex w-full sm:w-[390px] flex-col border-l shadow-xl transition-colors ${
        darkChrome
          ? 'border-[#334155] bg-[#1E293B] text-[#F1F5F9]'
          : 'border-[#CBD5E1] bg-white text-[#1E2430]'
      }`}
    >
      {/* Header */}
      <div
        className={`flex items-center justify-between border-b px-3 py-2.5 ${
          darkChrome ? 'border-[#334155] bg-[#0F172A]' : 'border-[#E2E8F0] bg-[#F8FAFC]'
        }`}
      >
        <div className="flex items-center gap-2 min-w-0">
          <div className="flex h-7 w-7 items-center justify-center rounded bg-[#185ABD] text-white shrink-0">
            <Bot className="h-4 w-4" aria-hidden="true" />
          </div>
          <div className="min-w-0">
            <div className="text-xs font-bold leading-tight truncate">{modeTitle} · Copilot</div>
            <div className="text-[10px] opacity-75 truncate">
              {settings.provider === 'gemini-free'
                ? `Приоритет: Gemini Free (${settings.geminiModel})`
                : settings.provider === 'local-ai'
                  ? `Локальный: ${settings.localModel}`
                  : `Windows AI: ${settings.windowsFoundryModel}`}
            </div>
          </div>
        </div>
        <div className="flex items-center gap-1 shrink-0">
          <button
            type="button"
            onClick={() => setShowPromptLibrary((v) => !v)}
            aria-pressed={showPromptLibrary}
            aria-label="Библиотека промптов"
            title="Библиотека промптов (готовые и свои шаблоны)"
            className={`rounded p-1.5 text-xs transition-colors ${
              showPromptLibrary
                ? 'bg-[#185ABD] text-white'
                : darkChrome
                  ? 'hover:bg-[#334155]'
                  : 'hover:bg-[#E2E8F0]'
            }`}
          >
            <Bookmark className="h-3.5 w-3.5" aria-hidden="true" />
          </button>
          <button
            type="button"
            onClick={() => setShowSettings((s) => !s)}
            title="Настройки провайдеров ИИ (Gemini, Ollama, Windows AI)"
            className={`rounded p-1.5 text-xs transition-colors ${
              showSettings
                ? 'bg-[#185ABD] text-white'
                : darkChrome
                  ? 'hover:bg-[#334155]'
                  : 'hover:bg-[#E2E8F0]'
            }`}
          >
            <Settings2 className="h-3.5 w-3.5" aria-hidden="true" />
          </button>
          <button
            type="button"
            onClick={() => setMessages((prev) => prev.slice(0, 1))}
            title="Очистить диалог"
            className={`rounded p-1.5 text-xs ${darkChrome ? 'hover:bg-[#334155]' : 'hover:bg-[#E2E8F0]'}`}
          >
            <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
          </button>
          <button
            type="button"
            onClick={onClose}
            aria-label="Закрыть ИИ-панель"
            className={`rounded p-1.5 text-xs ${darkChrome ? 'hover:bg-[#334155]' : 'hover:bg-[#E2E8F0]'}`}
          >
            <X className="h-4 w-4" aria-hidden="true" />
          </button>
        </div>
      </div>

      {/* 3-Engine Provider Switcher */}
      <div
        className={`grid grid-cols-3 gap-1 border-b p-2 ${
          darkChrome ? 'border-[#334155] bg-[#1E293B]' : 'border-[#E2E8F0] bg-[#F8FAFC]'
        }`}
      >
        {providerTabs.map(({ id, label, icon: Icon }) => {
          const active = settings.provider === id;
          return (
            <button
              key={id}
              type="button"
              onClick={() => updateSettings({ provider: id })}
              className={`flex items-center justify-center gap-1 rounded px-2 py-1.5 text-[11px] font-semibold transition-colors ${
                active
                  ? 'bg-[#185ABD] text-white shadow-xs'
                  : darkChrome
                    ? 'bg-[#0F172A] text-[#CBD5E1] hover:bg-[#334155]'
                    : 'bg-white border border-[#CBD5E1] text-[#334155] hover:bg-[#EFF6FF]'
              }`}
            >
              <Icon className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
              <span className="truncate">{label}</span>
            </button>
          );
        })}
      </div>

      {/* Mode Switcher: Live Chat vs AI Studio vs Agent Planner */}
      <div
        className={`grid grid-cols-3 border-b text-[11px] font-semibold ${
          darkChrome ? 'border-[#334155] bg-[#0F172A]' : 'border-[#E2E8F0] bg-white'
        }`}
      >
        <button
          type="button"
          onClick={() => setPanelTab('chat')}
          className={`py-2 text-center border-b-2 transition-colors ${
            panelTab === 'chat'
              ? 'border-[#185ABD] text-[#185ABD]'
              : 'border-transparent opacity-70 hover:opacity-100'
          }`}
        >
          Чат
        </button>
        <button
          type="button"
          onClick={() => setPanelTab('studio')}
          className={`py-2 text-center border-b-2 transition-colors ${
            panelTab === 'studio'
              ? 'border-[#185ABD] text-[#185ABD]'
              : 'border-transparent opacity-70 hover:opacity-100'
          }`}
        >
          ИИ-Студия (28)
        </button>
        <button
          type="button"
          onClick={() => setPanelTab('agent')}
          className={`py-2 text-center border-b-2 transition-colors ${
            panelTab === 'agent'
              ? 'border-[#185ABD] text-[#185ABD]'
              : 'border-transparent opacity-70 hover:opacity-100'
          }`}
        >
          Агент (План)
        </button>
      </div>

      {/* Collapsible Provider Configuration (No API Key inputs for Gemini!) */}
      {showSettings && (
        <div
          className={`border-b p-3 text-xs space-y-2.5 ${
            darkChrome ? 'border-[#334155] bg-[#0F172A]' : 'border-[#E2E8F0] bg-[#F8FAFC]'
          }`}
        >
          {settings.provider === 'gemini-free' && (
            <div className="space-y-2">
              <div className="flex items-center justify-between">
                <span className="font-semibold">Gemini (Бесплатный тир / этот аккаунт)</span>
                <span
                  className={`text-[10px] font-semibold px-1.5 py-0.5 rounded ${
                    geminiReady ? 'bg-[#DCFCE7] text-[#166534]' : 'bg-[#FEF3C7] text-[#92400E]'
                  }`}
                >
                  {geminiReady ? 'Подключён' : 'Ожидает ключ среды'}
                </span>
              </div>
              <label className="block space-y-1">
                <span className="text-[11px] opacity-75">Модель бесплатного тира:</span>
                <select
                  value={settings.geminiModel}
                  onChange={(e) =>
                    updateSettings({
                      geminiModel: e.target.value as 'gemini-helium' | 'gemini-3.5-flash-lite',
                    })
                  }
                  className={`w-full rounded border px-2 py-1.5 text-xs ${
                    darkChrome
                      ? 'border-[#475569] bg-[#1E293B] text-white'
                      : 'border-[#CBD5E1] bg-white text-[#1E2430]'
                  }`}
                >
                  <option value="gemini-helium">gemini-helium — Основная (баланс и точность)</option>
                  <option value="gemini-3.5-flash-lite">gemini-3.5-flash-lite — Сверхбыстрая</option>
                </select>
              </label>
            </div>
          )}

          {settings.provider === 'local-ai' && (
            <div className="space-y-2">
              <div className="flex items-center justify-between gap-2">
                <span className="font-semibold">Локальный ИИ (127.0.0.1)</span>
                <button
                  type="button"
                  onClick={() => void handleProbeLocalEngines()}
                  disabled={isProbing}
                  className="inline-flex items-center gap-1 rounded border border-[#185ABD] px-2 py-0.5 text-[10px] font-semibold text-[#185ABD] hover:bg-[#EFF6FF] disabled:opacity-50"
                >
                  <RefreshCw className={`h-3 w-3 ${isProbing ? 'animate-spin' : ''}`} />
                  <span>Сканировать порты</span>
                </button>
              </div>
              <div className="flex flex-wrap gap-1">
                {[
                  { label: 'Ollama :11434', url: 'http://127.0.0.1:11434', model: 'llama3.2' },
                  { label: 'LM Studio :1234', url: 'http://127.0.0.1:1234', model: 'local-model' },
                  { label: 'llama.cpp :8080', url: 'http://127.0.0.1:8080', model: 'default' },
                ].map((preset) => (
                  <button
                    key={preset.label}
                    type="button"
                    onClick={() =>
                      updateSettings({ localEndpoint: preset.url, localModel: preset.model })
                    }
                    className={`rounded border px-2 py-0.5 text-[10px] ${
                      settings.localEndpoint === preset.url
                        ? 'border-[#185ABD] bg-[#EFF6FF] text-[#185ABD] font-semibold'
                        : 'border-[#CBD5E1] bg-white text-[#334155]'
                    }`}
                  >
                    {preset.label}
                  </button>
                ))}
              </div>
              <div className="grid grid-cols-1 gap-1.5">
                <input
                  type="text"
                  value={settings.localEndpoint}
                  onChange={(e) => updateSettings({ localEndpoint: e.target.value })}
                  placeholder="http://127.0.0.1:11434"
                  className={`w-full rounded border px-2 py-1 text-xs font-mono ${
                    darkChrome
                      ? 'border-[#475569] bg-[#1E293B] text-white'
                      : 'border-[#CBD5E1] bg-white text-[#1E2430]'
                  }`}
                />
                <input
                  type="text"
                  value={settings.localModel}
                  onChange={(e) => updateSettings({ localModel: e.target.value })}
                  placeholder="Модель (например: llama3.2, qwen2.5, mistral)"
                  className={`w-full rounded border px-2 py-1 text-xs font-mono ${
                    darkChrome
                      ? 'border-[#475569] bg-[#1E293B] text-white'
                      : 'border-[#CBD5E1] bg-white text-[#1E2430]'
                  }`}
                />
              </div>
              {hardwareInfo && (
                <div
                  className={`rounded border p-2 text-[10px] leading-relaxed ${
                    darkChrome
                      ? 'border-[#334155] bg-[#1E293B] text-[#CBD5E1]'
                      : 'border-[#E2E8F0] bg-white text-[#475569]'
                  }`}
                >
                  <div className="flex items-center justify-between gap-2 font-semibold">
                    <span>
                      Профиль устройства: {hardwareInfo.os}/{hardwareInfo.arch} · {hardwareInfo.logicalCores} потоков
                    </span>
                    <button
                      type="button"
                      onClick={() => updateSettings({ localModel: hardwareInfo.recommendedLocalModel })}
                      className="text-[#185ABD] hover:underline whitespace-nowrap"
                    >
                      Выбрать {hardwareInfo.recommendedLocalModel}
                    </button>
                  </div>
                  <div className="mt-0.5 opacity-85">{hardwareInfo.advisorNote}</div>
                </div>
              )}
              {localEngines.length > 0 && (
                <div className="space-y-1 pt-1">
                  {localEngines.map((eng) => (
                    <div
                      key={eng.id}
                      className="flex items-center justify-between text-[10px] opacity-85"
                    >
                      <span>{eng.name}</span>
                      <span className={eng.available ? 'text-[#16A34A] font-semibold' : 'opacity-60'}>
                        {eng.available
                          ? `Онлайн (${eng.detectedModels.length || 1})`
                          : 'Офлайн'}
                      </span>
                    </div>
                  ))}
                </div>
              )}
            </div>
          )}

          {settings.provider === 'windows-copilot' && (
            <div className="space-y-2">
              <div className="font-semibold">Windows AI Copilot &amp; Foundry Local (Phi Silica)</div>
              <p className="text-[11px] opacity-80 leading-relaxed">
                Подключается к локальному Windows AI Foundry (:5272, NPU/ONNX) или открывает системный Windows 11 Copilot с передачей контекста документа.
              </p>
              <div className="grid grid-cols-1 gap-1.5">
                <input
                  type="text"
                  value={settings.windowsFoundryEndpoint}
                  onChange={(e) => updateSettings({ windowsFoundryEndpoint: e.target.value })}
                  placeholder="http://127.0.0.1:5272"
                  className={`w-full rounded border px-2 py-1 text-xs font-mono ${
                    darkChrome
                      ? 'border-[#475569] bg-[#1E293B] text-white'
                      : 'border-[#CBD5E1] bg-white text-[#1E2430]'
                  }`}
                />
                <input
                  type="text"
                  value={settings.windowsFoundryModel}
                  onChange={(e) => updateSettings({ windowsFoundryModel: e.target.value })}
                  placeholder="Phi-3.5-mini-instruct-generic-cpu"
                  className={`w-full rounded border px-2 py-1 text-xs font-mono ${
                    darkChrome
                      ? 'border-[#475569] bg-[#1E293B] text-white'
                      : 'border-[#CBD5E1] bg-white text-[#1E2430]'
                  }`}
                />
              </div>
              <button
                type="button"
                onClick={() => void handleWindowsCopilotLaunch()}
                className="w-full inline-flex items-center justify-center gap-1.5 rounded bg-[#0078D4] px-3 py-1.5 text-xs font-semibold text-white hover:bg-[#0063B1]"
              >
                <Monitor className="h-3.5 w-3.5" aria-hidden="true" />
                <span>Открыть системный Windows Copilot (Win+C)</span>
              </button>
            </div>
          )}

          {settings.provider !== 'gemini-free' && (
            <label className="flex items-center gap-2 pt-1 text-[11px] cursor-pointer">
              <input
                type="checkbox"
                checked={settings.autoFallbackToGemini}
                onChange={(e) => updateSettings({ autoFallbackToGemini: e.target.checked })}
                className="rounded border-[#CBD5E1]"
              />
              <span>Автоматический резерв на Gemini Free Tier, если локальный сервер не запущен</span>
            </label>
          )}
        </div>
      )}

      {/* Collapsible Saved Prompt Library */}
      {showPromptLibrary && (
        <div
          className={`shrink-0 border-b p-3 text-xs space-y-2 ${
            darkChrome ? 'border-[#334155] bg-[#0F172A]' : 'border-[#E2E8F0] bg-[#F8FAFC]'
          }`}
        >
          <div className="flex items-center justify-between">
            <span className="font-semibold">
              Библиотека промптов ({BUILTIN_PROMPT_LIBRARY.length + customPrompts.length})
            </span>
            <button
              type="button"
              onClick={() => setShowPromptLibrary(false)}
              aria-label="Скрыть библиотеку промптов"
              className="rounded p-0.5 opacity-70 hover:opacity-100"
            >
              <X className="h-3.5 w-3.5" />
            </button>
          </div>

          <div className="max-h-36 overflow-y-auto space-y-1 pr-0.5">
            {[...customPrompts, ...BUILTIN_PROMPT_LIBRARY].map((item) => (
              <div
                key={item.id}
                className={`flex items-center justify-between gap-1.5 rounded border px-2 py-1.5 ${
                  darkChrome ? 'border-[#334155] bg-[#1E293B]' : 'border-[#CBD5E1] bg-white'
                }`}
              >
                <button
                  type="button"
                  onClick={() => {
                    setInput(item.prompt);
                    setShowPromptLibrary(false);
                    onNotify(`Промпт «${item.title}» подставлен в поле запроса.`);
                  }}
                  className="min-w-0 flex-1 text-left hover:text-[#185ABD]"
                >
                  <div className="truncate font-semibold text-[11px]">{item.title}</div>
                  <div className="truncate text-[10px] opacity-70">{item.prompt}</div>
                </button>
                {!item.builtin && (
                  <button
                    type="button"
                    onClick={() => handleDeleteCustomPrompt(item.id)}
                    aria-label={`Удалить промпт ${item.title}`}
                    className="rounded p-1 text-[#B91C1C] hover:bg-[#FEF2F2] shrink-0"
                  >
                    <Trash2 className="h-3 w-3" />
                  </button>
                )}
              </div>
            ))}
          </div>

          <div className="space-y-1.5 border-t border-current/10 pt-2">
            <div className="text-[10px] font-semibold uppercase opacity-70">Добавить свой шаблон</div>
            <input
              type="text"
              value={newPromptTitle}
              onChange={(e) => setNewPromptTitle(e.target.value)}
              placeholder="Название шаблона..."
              aria-label="Название нового промпта"
              className={`w-full rounded border px-2 py-1 text-xs ${
                darkChrome
                  ? 'border-[#475569] bg-[#1E293B] text-white'
                  : 'border-[#CBD5E1] bg-white text-[#1E2430]'
              }`}
            />
            <input
              type="text"
              value={newPromptBody}
              onChange={(e) => setNewPromptBody(e.target.value)}
              placeholder="Текст промпта (или оставьте пустым — возьмётся из поля ввода)"
              aria-label="Текст нового промпта"
              className={`w-full rounded border px-2 py-1 text-xs ${
                darkChrome
                  ? 'border-[#475569] bg-[#1E293B] text-white'
                  : 'border-[#CBD5E1] bg-white text-[#1E2430]'
              }`}
            />
            <button
              type="button"
              onClick={handleSaveCustomPrompt}
              className="inline-flex items-center gap-1 rounded bg-[#185ABD] px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-[#144A9C]"
            >
              <Plus className="h-3 w-3" />
              <span>Сохранить промпт</span>
            </button>
          </div>
        </div>
      )}

      {panelTab === 'agent' ? (
        <AiAgentPlannerCard
          darkChrome={darkChrome}
          getCrossSuiteContext={getCrossSuiteContext}
          onSwitchMode={onSwitchMode}
          onInsertWordHtml={onInsertWordHtml}
          onInsertExcelFormula={onInsertExcelFormula}
          onAppendSlide={onAppendSlide}
          onNotify={onNotify}
        />
      ) : panelTab === 'studio' ? (
        <div className="flex-1 overflow-y-auto p-3 space-y-2.5 text-xs">
          <div className="text-[11px] opacity-80 leading-relaxed">
            28 встроенных ИИ-инструментов OmniOffice (Word, Excel 450+/SQL/ToolPak/CAS, PowerPoint, Прямые команды редактирования, Redlines, NDA-очистка, Кросс-сверка и Веб-поиск Google).
          </div>

          {/* 1. Word Tone & Style */}
          <div className={`rounded-md border p-2.5 space-y-2 ${darkChrome ? 'border-[#334155] bg-[#0F172A]' : 'border-[#CBD5E1] bg-[#F8FAFC]'}`}>
            <div className="flex items-center justify-between gap-2">
              <span className="font-semibold">1. Тон и стиль документа</span>
              <span className="font-mono text-[10px] font-semibold text-[#185ABD]">Word</span>
            </div>
            <div className="flex items-center gap-1.5">
              <select
                value={studioTone}
                onChange={(e) => setStudioTone(e.target.value as typeof studioTone)}
                aria-label="Выбор тона документа"
                className={`flex-1 rounded border px-2 py-1 text-[11px] ${darkChrome ? 'border-[#475569] bg-[#1E293B] text-white' : 'border-[#CBD5E1] bg-white'}`}
              >
                <option value="Деловой">Деловой (Executive)</option>
                <option value="Юридический">Юридический строгий</option>
                <option value="Краткий">Краткий телеграфный</option>
                <option value="Маркетинг">Маркетинговый продающий</option>
              </select>
              <button
                type="button"
                disabled={isLoading}
                onClick={() =>
                  launchStudioWorkflow(
                    'word',
                    'studio-tone',
                    `Перепиши текущий документ Word в стиле «${studioTone}». Сохрани факты и структуру, верни чистый HTML (h2, p, ul).`,
                    'word'
                  )
                }
                className="rounded bg-[#185ABD] px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-[#144A9C] disabled:opacity-50"
              >
                Переписать
              </button>
            </div>
          </div>

          {/* 2. Word Legal & Risk Audit */}
          <div className={`rounded-md border p-2.5 space-y-1.5 ${darkChrome ? 'border-[#334155] bg-[#0F172A]' : 'border-[#CBD5E1] bg-[#F8FAFC]'}`}>
            <div className="flex items-center justify-between gap-2">
              <span className="font-semibold">2. Юридический аудит и таблица рисков</span>
              <span className="font-mono text-[10px] font-semibold text-[#185ABD]">Word</span>
            </div>
            <p className="text-[11px] opacity-75">Поиск скрытых обязательств, пробелов и противоречий с HTML-таблицей митигации.</p>
            <button
              type="button"
              disabled={isLoading}
              onClick={() =>
                launchStudioWorkflow(
                  'word',
                  'studio-legal-audit',
                  'Проведи юридический и деловой аудит документа Word: выяви 5 ключевых рисков, спорных формулировок и пробелов. Верни чистую HTML-таблицу (Риск | Критичность | Комментарий | Рекомендуемая правка).',
                  'word'
                )
              }
              className="rounded bg-[#185ABD] px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-[#144A9C] disabled:opacity-50"
            >
              Запустить аудит
            </button>
          </div>

          {/* 3. Word Markup-Preserving Translation */}
          <div className={`rounded-md border p-2.5 space-y-2 ${darkChrome ? 'border-[#334155] bg-[#0F172A]' : 'border-[#CBD5E1] bg-[#F8FAFC]'}`}>
            <div className="flex items-center justify-between gap-2">
              <span className="font-semibold">3. Перевод с сохранением разметки</span>
              <span className="font-mono text-[10px] font-semibold text-[#185ABD]">Word</span>
            </div>
            <div className="flex items-center gap-1.5">
              <select
                value={studioLang}
                onChange={(e) => setStudioLang(e.target.value as typeof studioLang)}
                aria-label="Язык перевода"
                className={`flex-1 rounded border px-2 py-1 text-[11px] ${darkChrome ? 'border-[#475569] bg-[#1E293B] text-white' : 'border-[#CBD5E1] bg-white'}`}
              >
                <option value="EN">Английский (EN)</option>
                <option value="DE">Немецкий (DE)</option>
                <option value="ZH">Китайский (ZH)</option>
                <option value="ES">Испанский (ES)</option>
              </select>
              <button
                type="button"
                disabled={isLoading}
                onClick={() =>
                  launchStudioWorkflow(
                    'word',
                    'studio-translate',
                    `Переведи текущий документ на профессиональный язык (${studioLang}), полностью сохраняя заголовки, списки и таблицы в чистом HTML.`,
                    'word'
                  )
                }
                className="rounded bg-[#185ABD] px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-[#144A9C] disabled:opacity-50"
              >
                Перевести
              </button>
            </div>
          </div>

          {/* 4. Word Document Generator from Scratch */}
          <div className={`rounded-md border p-2.5 space-y-2 ${darkChrome ? 'border-[#334155] bg-[#0F172A]' : 'border-[#CBD5E1] bg-[#F8FAFC]'}`}>
            <div className="flex items-center justify-between gap-2">
              <span className="font-semibold">4. Генератор документа с нуля</span>
              <span className="font-mono text-[10px] font-semibold text-[#185ABD]">Word</span>
            </div>
            <div className="flex items-center gap-1.5">
              <select
                value={studioDocKind}
                onChange={(e) => setStudioDocKind(e.target.value as typeof studioDocKind)}
                aria-label="Тип документа"
                className={`flex-1 rounded border px-2 py-1 text-[11px] ${darkChrome ? 'border-[#475569] bg-[#1E293B] text-white' : 'border-[#CBD5E1] bg-white'}`}
              >
                <option value="Коммерческое предложение">Коммерческое предложение</option>
                <option value="Договор услуг">Договор оказания услуг</option>
                <option value="Техническое задание">Техническое задание (ГОСТ)</option>
                <option value="Регламент">Корпоративный регламент</option>
              </select>
              <button
                type="button"
                disabled={isLoading}
                onClick={() =>
                  launchStudioWorkflow(
                    'word',
                    'studio-doc-gen',
                    `Сгенерируй готовый структурированный документ «${studioDocKind}» с разделами, сроками, таблицей этапов и блоком подписей в чистом HTML (h1, h2, p, ul, table).`,
                    'word'
                  )
                }
                className="rounded bg-[#185ABD] px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-[#144A9C] disabled:opacity-50"
              >
                Создать
              </button>
            </div>
          </div>

          {/* 5. Excel Natural Language Formula Builder */}
          <div className={`rounded-md border p-2.5 space-y-2 ${darkChrome ? 'border-[#334155] bg-[#0F172A]' : 'border-[#CBD5E1] bg-[#F8FAFC]'}`}>
            <div className="flex items-center justify-between gap-2">
              <span className="font-semibold">5. Конструктор формул =AI (450+ функций)</span>
              <span className="font-mono text-[10px] font-semibold text-[#107C41]">Excel</span>
            </div>
            <input
              type="text"
              value={studioFormulaDesc}
              onChange={(e) => setStudioFormulaDesc(e.target.value)}
              aria-label="Описание расчёта для формулы Excel"
              className={`w-full rounded border px-2 py-1 text-[11px] ${darkChrome ? 'border-[#475569] bg-[#1E293B] text-white' : 'border-[#CBD5E1] bg-white'}`}
            />
            <button
              type="button"
              disabled={isLoading || !studioFormulaDesc.trim()}
              onClick={() =>
                launchStudioWorkflow(
                  'excel',
                  'studio-formula-builder',
                  `Напиши точную рабочую формулу Excel (совместимую с HyperFormula / Excel 365) для задачи: «${studioFormulaDesc.trim()}». Первой строкой верни ТОЛЬКО формулу начиная с "=", ниже дай краткое пояснение.`,
                  'excel'
                )
              }
              className="rounded bg-[#107C41] px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-[#0D6535] disabled:opacity-50"
            >
              Собрать формулу
            </button>
          </div>

          {/* 6. Excel Formula Debugger & Auditor */}
          <div className={`rounded-md border p-2.5 space-y-1.5 ${darkChrome ? 'border-[#334155] bg-[#0F172A]' : 'border-[#CBD5E1] bg-[#F8FAFC]'}`}>
            <div className="flex items-center justify-between gap-2">
              <span className="font-semibold">6. Отладчик и аудит формул</span>
              <span className="font-mono text-[10px] font-semibold text-[#107C41]">Excel</span>
            </div>
            <p className="text-[11px] opacity-75">Находит #DIV/0!, #REF!, #VALUE!, логические ошибки и предлагает исправленную формулу.</p>
            <button
              type="button"
              disabled={isLoading}
              onClick={() =>
                launchStudioWorkflow(
                  'excel',
                  'studio-formula-debug',
                  'Проведи аудит всех данных и формул текущего листа Excel. Найди потенциальные ошибки (#DIV/0!, #REF!, #VALUE!, несогласованность диапазонов) и предложи на первой строке исправленную защищённую формулу с IFERROR начиная с "=".',
                  'excel'
                )
              }
              className="rounded bg-[#107C41] px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-[#0D6535] disabled:opacity-50"
            >
              Проверить формулы
            </button>
          </div>

          {/* 7. Excel Smart Data Cleaning */}
          <div className={`rounded-md border p-2.5 space-y-1.5 ${darkChrome ? 'border-[#334155] bg-[#0F172A]' : 'border-[#CBD5E1] bg-[#F8FAFC]'}`}>
            <div className="flex items-center justify-between gap-2">
              <span className="font-semibold">7. Умная очистка и нормализация таблицы</span>
              <span className="font-mono text-[10px] font-semibold text-[#107C41]">Excel</span>
            </div>
            <p className="text-[11px] opacity-75">Приводит категории и числа к единому формату и готовит чистую таблицу для нового листа.</p>
            <button
              type="button"
              disabled={isLoading}
              onClick={() =>
                launchStudioWorkflow(
                  'excel',
                  'studio-clean-table',
                  'Нормализуй текущую таблицу Excel: убери лишние пробелы, унифицируй названия категорий, очисти числа от текстовых суффиксов и верни результат в виде чистой Markdown-таблицы с разделителем "|" (готовой к импорту на новый лист).',
                  'excel'
                )
              }
              className="rounded bg-[#107C41] px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-[#0D6535] disabled:opacity-50"
            >
              Очистить в новый лист
            </button>
          </div>

          {/* 8. Excel Forecast & Anomaly Detection */}
          <div className={`rounded-md border p-2.5 space-y-1.5 ${darkChrome ? 'border-[#334155] bg-[#0F172A]' : 'border-[#CBD5E1] bg-[#F8FAFC]'}`}>
            <div className="flex items-center justify-between gap-2">
              <span className="font-semibold">8. ИИ-Прогноз Q+1 и поиск аномалий</span>
              <span className="font-mono text-[10px] font-semibold text-[#107C41]">Excel</span>
            </div>
            <p className="text-[11px] opacity-75">Выявляет выбросы и перерасходы в бюджете, строит прогнозную формулу FORECAST / SLOPE.</p>
            <button
              type="button"
              disabled={isLoading}
              onClick={() =>
                launchStudioWorkflow(
                  'excel',
                  'studio-forecast',
                  'Проанализируй текущую таблицу Excel на предмет статистических аномалий и перерасходов. Первой строкой дай точную формулу прогноза =FORECAST(...) или =SLOPE(...), а ниже — список аномалий и прогноз на следующий квартал Q+1.',
                  'excel'
                )
              }
              className="rounded bg-[#107C41] px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-[#0D6535] disabled:opacity-50"
            >
              Построить прогноз
            </button>
          </div>

          {/* 9. Cross-Suite: Word -> 5-Slide Presentation */}
          <div className={`rounded-md border p-2.5 space-y-1.5 ${darkChrome ? 'border-[#7C2D12] bg-[#1E293B]' : 'border-[#FDBA74] bg-[#FFF7ED]'}`}>
            <div className="flex items-center justify-between gap-2">
              <span className="font-semibold">9. Документ Word → Презентация (5 слайдов)</span>
              <span className="font-mono text-[10px] font-semibold text-[#C43E1C]">Cross-Suite</span>
            </div>
            <p className="text-[11px] opacity-80">Читает ваш текущий документ Word и собирает готовую 5-слайдовую презентацию (Титул, KPI, Таблица, Таймлайн, График).</p>
            <button
              type="button"
              disabled={isLoading}
              onClick={() =>
                launchStudioWorkflow(
                  'powerpoint',
                  'studio-word-to-slides',
                  'Преобразуй приложенный документ Word в презентацию из 5 слайдов. Верни ТОЛЬКО валидный JSON-массив объектов [{"title","subtitle","body","layout","notes"}] с макетами: 1) "title", 2) "metrics" (Значение | Подпись), 3) "table" (Колонка 1 | Колонка 2 | Колонка 3), 4) "timeline" (Этап | Описание), 5) "chart" (Категория | Число).',
                  'word'
                )
              }
              className="rounded bg-[#C43E1C] px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-[#A63417] disabled:opacity-50"
            >
              Word → 5 слайдов
            </button>
          </div>

          {/* 10. PowerPoint Speaker Coach + 5 Executive Q&A */}
          <div className={`rounded-md border p-2.5 space-y-1.5 ${darkChrome ? 'border-[#334155] bg-[#0F172A]' : 'border-[#CBD5E1] bg-[#F8FAFC]'}`}>
            <div className="flex items-center justify-between gap-2">
              <span className="font-semibold">10. Репетитор докладчика + 5 сложных Q&amp;A</span>
              <span className="font-mono text-[10px] font-semibold text-[#C43E1C]">Slides</span>
            </div>
            <p className="text-[11px] opacity-75">Пишет поминутный сценарий выступления по всем слайдам и 5 жёстких вопросов руководства с готовыми ответами.</p>
            <button
              type="button"
              disabled={isLoading}
              onClick={() =>
                launchStudioWorkflow(
                  'powerpoint',
                  'studio-speaker-coach',
                  'На основе текущей презентации напиши: 1) Чёткий тайминг и речь докладчика по каждому слайду (всего 3 минуты); 2) 5 самых сложных вопросов от руководства/инвесторов с убедительными аргументированными ответами.',
                  'slides'
                )
              }
              className="rounded bg-[#C43E1C] px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-[#A63417] disabled:opacity-50"
            >
              Подготовить выступление
            </button>
          </div>

          {/* 11. SmartArt Mermaid Diagram Generator */}
          <div className={`rounded-md border p-2.5 space-y-2 ${darkChrome ? 'border-[#334155] bg-[#0F172A]' : 'border-[#BFDBFE] bg-[#EFF6FF]'}`}>
            <div className="flex items-center justify-between gap-2">
              <span className="font-semibold">11. Генератор SmartArt-диаграмм (Mermaid)</span>
              <span className="font-mono text-[10px] font-semibold text-[#185ABD]">Word + Slides</span>
            </div>
            <input
              type="text"
              value={studioMermaidPrompt}
              onChange={(e) => setStudioMermaidPrompt(e.target.value)}
              aria-label="Описание диаграммы SmartArt"
              className={`w-full rounded border px-2 py-1 text-[11px] ${darkChrome ? 'border-[#475569] bg-[#1E293B] text-white' : 'border-[#CBD5E1] bg-white'}`}
            />
            <button
              type="button"
              disabled={isLoading || !studioMermaidPrompt.trim()}
              onClick={() =>
                launchStudioWorkflow(
                  activeMode === 'excel' ? 'word' : activeMode,
                  'studio-mermaid-smartart',
                  `Создай наглядную диаграмму Mermaid (flowchart TD, gantt, mindmap или sequenceDiagram) по описанию: «${studioMermaidPrompt.trim()}». Верни валидный блок \`\`\`mermaid ... \`\`\` с понятными русскими подписями в кавычках.`,
                  undefined
                )
              }
              className="inline-flex items-center gap-1 rounded bg-[#185ABD] px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-[#144A9C] disabled:opacity-50"
            >
              <Network className="h-3.5 w-3.5" />
              <span>Сгенерировать схему</span>
            </button>
          </div>

          {/* 12. Live Web Research with Google Search Grounding */}
          <div className={`rounded-md border p-2.5 space-y-2 ${darkChrome ? 'border-[#166534] bg-[#0F172A]' : 'border-[#BBF7D0] bg-[#F0FDF4]'}`}>
            <div className="flex items-center justify-between gap-2">
              <span className="font-semibold">12. Веб-исследование (Google Search)</span>
              <span className="font-mono text-[10px] font-semibold text-[#107C41]">Live Web</span>
            </div>
            <input
              type="text"
              value={studioResearchQuery}
              onChange={(e) => setStudioResearchQuery(e.target.value)}
              aria-label="Запрос для веб-исследования"
              className={`w-full rounded border px-2 py-1 text-[11px] ${darkChrome ? 'border-[#475569] bg-[#1E293B] text-white' : 'border-[#CBD5E1] bg-white'}`}
            />
            <button
              type="button"
              disabled={isLoading || !studioResearchQuery.trim()}
              onClick={() =>
                launchStudioWorkflow(
                  'word',
                  'studio-web-research',
                  `Проведи актуальное аналитическое исследование по теме: «${studioResearchQuery.trim()}». Используй актуальные данные из поиска, приведи конкретные факты, цифры и структурируй отчёт в чистом HTML (h2, p, ul).`,
                  'word',
                  { useWebSearch: true }
                )
              }
              className="inline-flex items-center gap-1 rounded bg-[#107C41] px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-[#0D6535] disabled:opacity-50"
            >
              <Globe className="h-3.5 w-3.5" />
              <span>Найти факты и собрать справку</span>
            </button>
          </div>

          {/* 13. Handlebars Mail Merge Template Generator */}
          <div className={`rounded-md border p-2.5 space-y-2 ${darkChrome ? 'border-[#334155] bg-[#0F172A]' : 'border-[#CBD5E1] bg-[#F8FAFC]'}`}>
            <div className="flex items-center justify-between gap-2">
              <span className="font-semibold">13. Авто-шаблон рассылки Mail Merge (Handlebars)</span>
              <span className="font-mono text-[10px] font-semibold text-[#185ABD]">Word</span>
            </div>
            <input
              type="text"
              value={studioMailMergeBrief}
              onChange={(e) => setStudioMailMergeBrief(e.target.value)}
              aria-label="Описание шаблона рассылки Mail Merge"
              className={`w-full rounded border px-2 py-1 text-[11px] ${darkChrome ? 'border-[#475569] bg-[#1E293B] text-white' : 'border-[#CBD5E1] bg-white'}`}
            />
            <button
              type="button"
              disabled={isLoading || !studioMailMergeBrief.trim()}
              onClick={() =>
                launchStudioWorkflow(
                  'word',
                  'studio-mail-merge',
                  `Создай профессиональный шаблон письма/документа для пакетной рассылки MS Word Mail Merge (Handlebars) по задаче: «${studioMailMergeBrief.trim()}». Обязательно используй теги {{Имя}}, {{Компания}}, {{Сумма}} и блок подписи. Верни чистый HTML (h1, p, ul).`,
                  'word'
                )
              }
              className="rounded bg-[#185ABD] px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-[#144A9C] disabled:opacity-50"
            >
              Создать шаблон с тегами
            </button>
          </div>

          {/* 14. Excel Statistical ToolPak Deep Dive + Formula */}
          <div className={`rounded-md border p-2.5 space-y-1.5 ${darkChrome ? 'border-[#166534] bg-[#0F172A]' : 'border-[#BBF7D0] bg-[#F0FDF4]'}`}>
            <div className="flex items-center justify-between gap-2">
              <span className="font-semibold">14. Статистический разбор + Регрессия (ToolPak ИИ)</span>
              <span className="font-mono text-[10px] font-semibold text-[#107C41]">Excel</span>
            </div>
            <p className="text-[11px] opacity-75">Оценивает разброс, корреляцию План/Факт, скрытые выбросы и предлагает точную формулу расчёта риска.</p>
            <button
              type="button"
              disabled={isLoading}
              onClick={() =>
                launchStudioWorkflow(
                  'excel',
                  'studio-stats-toolpak',
                  'Проведи статистический разбор текущей таблицы Excel: оцени среднее, медиану, разброс, корреляцию между столбцами План и Факт, выяви выбросы и риски бюджета. Первой строкой верни рабочую формулу Excel (например =CORREL(C2:C6,D2:D6) или =STDEV(C2:C6)), а ниже — краткие управленческие выводы.',
                  'excel'
                )
              }
              className="rounded bg-[#107C41] px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-[#0D6535] disabled:opacity-50"
            >
              Выполнить стат-разбор
            </button>
          </div>

          {/* 15. Cross-Suite: Excel Sheet -> Executive Word Analytical Report */}
          <div className={`rounded-md border p-2.5 space-y-1.5 ${darkChrome ? 'border-[#7C2D12] bg-[#1E293B]' : 'border-[#FDBA74] bg-[#FFF7ED]'}`}>
            <div className="flex items-center justify-between gap-2">
              <span className="font-semibold">15. Таблица Excel → Аналитический отчёт Word</span>
              <span className="font-mono text-[10px] font-semibold text-[#C43E1C]">Cross-Suite</span>
            </div>
            <p className="text-[11px] opacity-80">Читает текущую книгу Excel, считает отклонения план/факт и собирает готовый управленческий отчёт с KPI-таблицей для OmniWord.</p>
            <button
              type="button"
              disabled={isLoading}
              onClick={() =>
                launchStudioWorkflow(
                  'word',
                  'studio-excel-to-word-report',
                  'На основе приложенной таблицы Excel подготовь готовый аналитический отчёт для руководства в чистом HTML (h1, h2, p, ul, table): 1) Резюме и ключевые KPI; 2) Сводная HTML-таблица отклонений План/Факт; 3) 3 главные статьи экономии и перерасхода; 4) Конкретные управленческие рекомендации.',
                  'excel'
                )
              }
              className="rounded bg-[#C43E1C] px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-[#A63417] disabled:opacity-50"
            >
              Excel → Отчёт Word
            </button>
          </div>

          {/* 16. Scientific Calculation + LaTeX + Excel Formula */}
          <div className={`rounded-md border p-2.5 space-y-2 ${darkChrome ? 'border-[#334155] bg-[#0F172A]' : 'border-[#BFDBFE] bg-[#EFF6FF]'}`}>
            <div className="flex items-center justify-between gap-2">
              <span className="font-semibold">16. Научный расчёт + LaTeX (Math.js + KaTeX)</span>
              <span className="font-mono text-[10px] font-semibold text-[#185ABD]">Word + Excel</span>
            </div>
            <input
              type="text"
              value={studioMathProblem}
              onChange={(e) => setStudioMathProblem(e.target.value)}
              aria-label="Условие научной или финансовой задачи"
              className={`w-full rounded border px-2 py-1 text-[11px] ${darkChrome ? 'border-[#475569] bg-[#1E293B] text-white' : 'border-[#CBD5E1] bg-white'}`}
            />
            <button
              type="button"
              disabled={isLoading || !studioMathProblem.trim()}
              onClick={() =>
                launchStudioWorkflow(
                  activeMode === 'powerpoint' ? 'word' : activeMode,
                  'studio-scientific-cas',
                  `Реши научно-финансовую задачу: «${studioMathProblem.trim()}». Обязательно верни: 1) На первой строке готовую рабочую формулу Excel начиная с "="; 2) Формулу в нотации LaTeX (для вставки в KaTeX); 3) Пошаговый расчёт и точный итоговый ответ.`,
                  undefined
                )
              }
              className="rounded bg-[#185ABD] px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-[#144A9C] disabled:opacity-50"
            >
              Рассчитать + LaTeX
            </button>
          </div>

          {/* 17. AlaSQL Power Query SQL Generator */}
          <div className={`rounded-md border p-2.5 space-y-2 ${darkChrome ? 'border-[#166534] bg-[#0F172A]' : 'border-[#BBF7D0] bg-[#F0FDF4]'}`}>
            <div className="flex items-center justify-between gap-2">
              <span className="font-semibold">17. Генератор SQL / Power Query (AlaSQL)</span>
              <span className="font-mono text-[10px] font-semibold text-[#107C41]">Excel</span>
            </div>
            <input
              type="text"
              value={studioSqlBrief}
              onChange={(e) => setStudioSqlBrief(e.target.value)}
              aria-label="Описание SQL-запроса для Excel"
              className={`w-full rounded border px-2 py-1 text-[11px] ${darkChrome ? 'border-[#475569] bg-[#1E293B] text-white' : 'border-[#CBD5E1] bg-white'}`}
            />
            <button
              type="button"
              disabled={isLoading || !studioSqlBrief.trim()}
              onClick={() =>
                launchStudioWorkflow(
                  'excel',
                  'studio-alasql-builder',
                  `На основе заголовков и строк текущей таблицы Excel напиши точный SQL-запрос для движка AlaSQL (используй синтаксис SELECT ... FROM ? с квадратными скобками для кириллических колонок) по задаче: «${studioSqlBrief.trim()}». Верни SQL в блоке \`\`\`sql ... \`\`\` и краткое пояснение.`,
                  'excel'
                )
              }
              className="rounded bg-[#107C41] px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-[#0D6535] disabled:opacity-50"
            >
              Сгенерировать SQL
            </button>
          </div>

          {/* 18. GitHub Release Notes & Changelog Generator */}
          <div className={`rounded-md border p-2.5 space-y-1.5 ${darkChrome ? 'border-[#334155] bg-[#0F172A]' : 'border-[#CBD5E1] bg-[#F8FAFC]'}`}>
            <div className="flex items-center justify-between gap-2">
              <span className="font-semibold">18. Чейнджлог релиза для GitHub Releases</span>
              <span className="font-mono text-[10px] font-semibold text-[#185ABD]">Word / Releases</span>
            </div>
            <p className="text-[11px] opacity-75">Составляет структурированное описание релиза (.exe/.msi/.apk) с ключевыми фичами и заметками обновления.</p>
            <button
              type="button"
              disabled={isLoading}
              onClick={() =>
                launchStudioWorkflow(
                  'word',
                  'studio-github-release-notes',
                  'Подготовь профессиональный текст Release Notes для публикации на вкладке GitHub Releases (Windows .exe/.msi + Android .apk) по текущему документу OmniOffice: 1) Заголовок и краткое резюме; 2) Новые возможности; 3) Улучшения производительности и безопасности; 4) Инструкция по обновлению. Верни чистый HTML (h2, p, ul).',
                  'word'
                )
              }
              className="rounded bg-[#185ABD] px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-[#144A9C] disabled:opacity-50"
            >
              Собрать Release Notes
            </button>
          </div>

          <div className="pt-1 text-[10px] font-bold uppercase tracking-wider opacity-70">
            Топ-10 новых ИИ-функций (Прямое управление документами)
          </div>

          {/* 19. AI Direct Document Command Agent */}
          <div className={`rounded-md border p-2.5 space-y-1.5 ${darkChrome ? 'border-[#1D4ED8] bg-[#1E293B]' : 'border-[#93C5FD] bg-[#EFF6FF]'}`}>
            <div className="flex items-center justify-between gap-2">
              <span className="font-semibold">19. ИИ-Исполнитель команд в документе</span>
              <span className="font-mono text-[10px] font-semibold text-[#185ABD]">All Docs</span>
            </div>
            <p className="text-[11px] opacity-80">Прямая редактура по указанию: добавляет разделы, правит ячейки Excel, меняет слайды и темы с откатом.</p>
            <button
              type="button"
              disabled={isLoading}
              onClick={() =>
                launchStudioWorkflow(
                  activeMode,
                  'studio-command-polish',
                  activeMode === 'excel'
                    ? 'Добавь итоговую строку в конце таблицы с формулами SUM и переименуй лист в понятное деловое название.'
                    : activeMode === 'powerpoint'
                      ? 'Улучши формулировки на активном слайде, сделай заголовок ударным и добавь заметки докладчика.'
                      : 'Проверь текущий документ Word, улучши формулировки через точечные правки и добавь краткий блок выводов в конец.',
                  undefined,
                  { forceCommandMode: true }
                )
              }
              className="inline-flex items-center gap-1 rounded bg-[#185ABD] px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-[#144A9C] disabled:opacity-50"
            >
              <Zap className="h-3 w-3" />
              <span>Выполнить в редакторе</span>
            </button>
          </div>

          {/* 20. AI Track Changes Redline Reviewer */}
          <div className={`rounded-md border p-2.5 space-y-1.5 ${darkChrome ? 'border-[#334155] bg-[#0F172A]' : 'border-[#CBD5E1] bg-[#F8FAFC]'}`}>
            <div className="flex items-center justify-between gap-2">
              <span className="font-semibold">20. ИИ-Рецензент (Track Changes Redlines)</span>
              <span className="font-mono text-[10px] font-semibold text-[#185ABD]">Word</span>
            </div>
            <p className="text-[11px] opacity-75">Находит слабые фразы, канцеляризмы и ошибки, формирует точечные замены word_apply_redlines прямо в текст.</p>
            <button
              type="button"
              disabled={isLoading}
              onClick={() =>
                launchStudioWorkflow(
                  'word',
                  'studio-ai-redlines',
                  'Проанализируй документ Word и примени точечные редакторские правки (используй операцию word_apply_redlines с массивом edits: before -> after, reason), сделав текст чётче и сильнее.',
                  'word',
                  { forceCommandMode: true }
                )
              }
              className="rounded bg-[#185ABD] px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-[#144A9C] disabled:opacity-50"
            >
              Применить ИИ-правки
            </button>
          </div>

          {/* 21. AI PII / NDA Anonymizer */}
          <div className={`rounded-md border p-2.5 space-y-1.5 ${darkChrome ? 'border-[#334155] bg-[#0F172A]' : 'border-[#CBD5E1] bg-[#F8FAFC]'}`}>
            <div className="flex items-center justify-between gap-2">
              <span className="font-semibold">21. ИИ-Обезличивание под NDA (ФИО / Контакты)</span>
              <span className="font-mono text-[10px] font-semibold text-[#185ABD]">Word</span>
            </div>
            <p className="text-[11px] opacity-75">Находит упоминания ФИО, телефонов, ИНН, контрагентов и заменяет на безопасные маски перед отправкой.</p>
            <button
              type="button"
              disabled={isLoading}
              onClick={() =>
                launchStudioWorkflow(
                  'word',
                  'studio-ai-nda-anonymize',
                  'Найди в документе все персональные данные, ФИО, названия сторонних компаний, телефоны, e-mail и реквизиты и замени их на нейтральные маски [СТОРОНА А], [ФИО СКРЫТО], [КОНТАКТ] через word_apply_redlines или word_replace_text.',
                  'word',
                  { forceCommandMode: true }
                )
              }
              className="rounded bg-[#185ABD] px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-[#144A9C] disabled:opacity-50"
            >
              Обезличить документ
            </button>
          </div>

          {/* 22. AI Action Items Extractor -> Excel Sheet */}
          <div className={`rounded-md border p-2.5 space-y-1.5 ${darkChrome ? 'border-[#166534] bg-[#0F172A]' : 'border-[#BBF7D0] bg-[#F0FDF4]'}`}>
            <div className="flex items-center justify-between gap-2">
              <span className="font-semibold">22. ИИ-Экстрактор поручений (Word → Лист Excel)</span>
              <span className="font-mono text-[10px] font-semibold text-[#107C41]">Word → Excel</span>
            </div>
            <p className="text-[11px] opacity-75">Извлекает задачи, ответственных, сроки и приоритет из документа Word прямо в новый лист Excel.</p>
            <button
              type="button"
              disabled={isLoading}
              onClick={() =>
                launchStudioWorkflow(
                  'excel',
                  'studio-ai-action-items',
                  'Прочитай документ Word и создай в Excel новый лист «Поручения_ИИ» (операция excel_add_sheet) со столбцами: Задача | Ответственный | Срок | Приоритет | Статус.',
                  'word',
                  { forceCommandMode: true }
                )
              }
              className="rounded bg-[#107C41] px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-[#0D6535] disabled:opacity-50"
            >
              Создать лист поручений
            </button>
          </div>

          {/* 23. AI What-If 3-Scenario Stress Test */}
          <div className={`rounded-md border p-2.5 space-y-1.5 ${darkChrome ? 'border-[#166534] bg-[#0F172A]' : 'border-[#BBF7D0] bg-[#F0FDF4]'}`}>
            <div className="flex items-center justify-between gap-2">
              <span className="font-semibold">23. ИИ 3-Сценарийный стресс-тест (What-If)</span>
              <span className="font-mono text-[10px] font-semibold text-[#107C41]">Excel</span>
            </div>
            <p className="text-[11px] opacity-75">Строит новый лист сравнения: Пессимистичный (-20%), Базовый и Оптимистичный (+25%) с формулами.</p>
            <button
              type="button"
              disabled={isLoading}
              onClick={() =>
                launchStudioWorkflow(
                  'excel',
                  'studio-ai-whatif-3',
                  'На основе текущей таблицы Excel создай новый лист «Сценарии_ИИ» (excel_add_sheet) со столбцами: Показатель | Пессимистичный (-20%) | Базовый | Оптимистичный (+25%) | Разброс (формула Excel), используя реальные цифры из таблицы.',
                  'excel',
                  { forceCommandMode: true }
                )
              }
              className="rounded bg-[#107C41] px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-[#0D6535] disabled:opacity-50"
            >
              Построить 3 сценария
            </button>
          </div>

          {/* 24. AI Excel 365 LET/XLOOKUP Formula Constructor & Direct Insert */}
          <div className={`rounded-md border p-2.5 space-y-2 ${darkChrome ? 'border-[#166534] bg-[#0F172A]' : 'border-[#BBF7D0] bg-[#F0FDF4]'}`}>
            <div className="flex items-center justify-between gap-2">
              <span className="font-semibold">24. Конструктор Excel 365 (LET / XLOOKUP) в ячейку</span>
              <span className="font-mono text-[10px] font-semibold text-[#107C41]">Excel</span>
            </div>
            <input
              type="text"
              value={studioFormula365Brief}
              onChange={(e) => setStudioFormula365Brief(e.target.value)}
              aria-label="Задача для современной формулы Excel 365"
              className={`w-full rounded border px-2 py-1 text-[11px] ${darkChrome ? 'border-[#475569] bg-[#1E293B] text-white' : 'border-[#CBD5E1] bg-white'}`}
            />
            <button
              type="button"
              disabled={isLoading || !studioFormula365Brief.trim()}
              onClick={() =>
                launchStudioWorkflow(
                  'excel',
                  'studio-ai-excel365-formula',
                  `Собери формулу Excel 365 (LET/XLOOKUP/FILTER/IFERROR) под задачу: «${studioFormula365Brief.trim()}» и запиши её в свободную ячейку (например G2 или H2, с подписью в G1) через операцию excel_set_cells.`,
                  'excel',
                  { forceCommandMode: true }
                )
              }
              className="rounded bg-[#107C41] px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-[#0D6535] disabled:opacity-50"
            >
              Записать формулу в лист
            </button>
          </div>

          {/* 25. AI Pitch Doctor (Live Slide Enhancer) */}
          <div className={`rounded-md border p-2.5 space-y-1.5 ${darkChrome ? 'border-[#7C2D12] bg-[#1E293B]' : 'border-[#FDBA74] bg-[#FFF7ED]'}`}>
            <div className="flex items-center justify-between gap-2">
              <span className="font-semibold">25. ИИ Pitch Doctor (Усиление слайда)</span>
              <span className="font-mono text-[10px] font-semibold text-[#C43E1C]">PowerPoint</span>
            </div>
            <p className="text-[11px] opacity-80">Переписывает активный слайд: сокращает воду, добавляет чёткие цифры и обновляет заметки спикера напрямую.</p>
            <button
              type="button"
              disabled={isLoading}
              onClick={() =>
                launchStudioWorkflow(
                  'powerpoint',
                  'studio-ai-pitch-doctor',
                  'Отредактируй текущий активный слайд PowerPoint (slides_update_active): сделай заголовок ориентированным на результат, оставь 3–4 ударных тезиса с цифрами и напиши живые заметки спикера.',
                  'slides',
                  { forceCommandMode: true }
                )
              }
              className="rounded bg-[#C43E1C] px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-[#A63417] disabled:opacity-50"
            >
              Усилить активный слайд
            </button>
          </div>

          {/* 26. AI Cross-Suite Fact-Check (Word <-> Excel) */}
          <div className={`rounded-md border p-2.5 space-y-1.5 ${darkChrome ? 'border-[#334155] bg-[#0F172A]' : 'border-[#CBD5E1] bg-[#F8FAFC]'}`}>
            <div className="flex items-center justify-between gap-2">
              <span className="font-semibold">26. ИИ Кросс-сверка фактов (Word ↔ Excel)</span>
              <span className="font-mono text-[10px] font-semibold text-[#185ABD]">Cross-Suite</span>
            </div>
            <p className="text-[11px] opacity-75">Сверяет цифры, бюджеты и суммы между текстом Word и таблицей Excel, выявляя расхождения.</p>
            <button
              type="button"
              disabled={isLoading}
              onClick={() =>
                launchStudioWorkflow(
                  activeMode,
                  'studio-ai-fact-check',
                  'Сравни все числовые показатели, сроки и факты между документом Word, книгой Excel и слайдами. Перечисли совпадающие факты и возможные расхождения (операции оставь пустыми, ответ дай в reply).',
                  undefined,
                  { forceCommandMode: true }
                )
              }
              className="rounded bg-[#185ABD] px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-[#144A9C] disabled:opacity-50"
            >
              Проверить расхождения
            </button>
          </div>

          {/* 27. AI FAQ & Training Quiz Generator */}
          <div className={`rounded-md border p-2.5 space-y-1.5 ${darkChrome ? 'border-[#334155] bg-[#0F172A]' : 'border-[#CBD5E1] bg-[#F8FAFC]'}`}>
            <div className="flex items-center justify-between gap-2">
              <span className="font-semibold">27. ИИ-Генератор FAQ и теста знаний (5 Q&amp;A)</span>
              <span className="font-mono text-[10px] font-semibold text-[#185ABD]">Word</span>
            </div>
            <p className="text-[11px] opacity-75">Создаёт 5 частых вопросов с точными ответами по текущему документу и добавляет раздел в конец Word.</p>
            <button
              type="button"
              disabled={isLoading}
              onClick={() =>
                launchStudioWorkflow(
                  'word',
                  'studio-ai-faq-quiz',
                  'На основе текущего документа Word сформируй блок «Частые вопросы (FAQ) и проверка знаний» (5 вопросов с развёрнутыми ответами в чистом HTML <h2>, <h3>, <p>) и добавь его в конец документа через word_append_html.',
                  'word',
                  { forceCommandMode: true }
                )
              }
              className="rounded bg-[#185ABD] px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-[#144A9C] disabled:opacity-50"
            >
              Добавить FAQ в Word
            </button>
          </div>

          {/* 28. AI Multi-Channel Adapter */}
          <div className={`rounded-md border p-2.5 space-y-2 ${darkChrome ? 'border-[#334155] bg-[#0F172A]' : 'border-[#CBD5E1] bg-[#F8FAFC]'}`}>
            <div className="flex items-center justify-between gap-2">
              <span className="font-semibold">28. ИИ-Адаптер под канал (Email / Мессенджер)</span>
              <span className="font-mono text-[10px] font-semibold text-[#185ABD]">Comms</span>
            </div>
            <div className="flex items-center gap-1.5">
              <select
                value={studioChannelKind}
                onChange={(e) => setStudioChannelKind(e.target.value as typeof studioChannelKind)}
                aria-label="Выбор канала коммуникации"
                className={`flex-1 rounded border px-2 py-1 text-[11px] ${darkChrome ? 'border-[#475569] bg-[#1E293B] text-white' : 'border-[#CBD5E1] bg-white'}`}
              >
                <option value="Деловое письмо (Email)">Деловое письмо (Email)</option>
                <option value="Пост / Сообщение в мессенджер">Мессенджер (Telegram / Slack)</option>
                <option value="Служебная записка">Служебная записка</option>
              </select>
              <button
                type="button"
                disabled={isLoading}
                onClick={() =>
                  launchStudioWorkflow(
                    'word',
                    'studio-ai-channel-adapt',
                    `Преобразуй ключевое содержание активного документа в формат «${studioChannelKind}» с темой, чёткими буллетами и призывом к действию.`,
                    undefined
                  )
                }
                className="rounded bg-[#185ABD] px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-[#144A9C] disabled:opacity-50"
              >
                Сформировать
              </button>
            </div>
          </div>
        </div>
      ) : (
        <>
          {/* Quick Actions for Active Editor */}
          <div
            className={`border-b px-3 py-2 ${
              darkChrome ? 'border-[#334155] bg-[#1E293B]' : 'border-[#E2E8F0] bg-white'
            }`}
          >
            <div className="mb-1.5 text-[10px] font-semibold uppercase tracking-wide opacity-65">
              Быстрые команды ({modeTitle})
            </div>
            <div className="flex flex-wrap gap-1">
              {QUICK_ACTIONS[activeMode].map((qa) => (
                <button
                  key={qa.id}
                  type="button"
                  disabled={isLoading}
                  onClick={() => void handleSend(qa.prompt, qa.id)}
                  className={`rounded border px-2 py-1 text-[11px] font-medium transition-colors disabled:opacity-50 ${
                    darkChrome
                      ? 'border-[#475569] bg-[#0F172A] text-[#E2E8F0] hover:border-[#60A5FA]'
                      : 'border-[#CBD5E1] bg-[#F8FAFC] text-[#1E2430] hover:border-[#185ABD] hover:bg-[#EFF6FF]'
                  }`}
                >
                  {qa.label}
                </button>
              ))}
            </div>
          </div>

          {/* Chat Messages */}
          <div className="flex-1 overflow-y-auto p-3 space-y-3">
            {messages.map((msg) => (
              <div
                key={msg.id}
                className={`rounded-lg p-2.5 text-xs leading-relaxed ${
                  msg.role === 'user'
                    ? 'ml-6 bg-[#185ABD] text-white'
                    : darkChrome
                      ? 'mr-2 border border-[#334155] bg-[#0F172A] text-[#E2E8F0]'
                      : 'mr-2 border border-[#E2E8F0] bg-[#F8FAFC] text-[#1E2430]'
                }`}
              >
                {msg.providerLabel && msg.role === 'assistant' && (
                  <div className="mb-1 text-[10px] font-semibold text-[#185ABD] dark:text-[#60A5FA]">
                    {msg.providerLabel}
                  </div>
                )}
                <div className="whitespace-pre-wrap break-words">{msg.text || (isLoading ? '…' : '')}</div>

                {/* Live Mermaid SmartArt preview inside AI message */}
                {msg.extractedMermaid && (
                  <div className="mt-2 rounded border border-[#CBD5E1] bg-white p-2 space-y-2">
                    <MermaidDiagram code={msg.extractedMermaid} />
                    <div className="flex flex-wrap items-center gap-1.5">
                      <button
                        type="button"
                        onClick={async () => {
                          try {
                            const png = await renderMermaidToPngDataUrl(msg.extractedMermaid!);
                            onInsertWordHtml(`<p><img src="${png}" alt="SmartArt Mermaid" /></p>`);
                            onNotify('Схема SmartArt (Mermaid) вставлена в OmniWord.');
                          } catch {
                            onNotify('Не удалось экспортировать диаграмму в PNG.');
                          }
                        }}
                        className="inline-flex items-center gap-1 rounded bg-[#185ABD] px-2 py-1 text-[11px] font-semibold text-white hover:bg-[#144A9C]"
                      >
                        <Network className="h-3 w-3" />
                        <span>Схему в Word</span>
                      </button>
                      <button
                        type="button"
                        onClick={async () => {
                          try {
                            const png = await renderMermaidToPngDataUrl(msg.extractedMermaid!);
                            onAppendSlide({
                              id: `ai-mermaid-${Date.now()}`,
                              title: 'Схема SmartArt (ИИ)',
                              subtitle: 'Построено движком Mermaid.js',
                              body: '• Автоматически сгенерированная схема процесса',
                              notes: 'Схема создана через ИИ Copilot + Mermaid.',
                              layout: 'bullets',
                              transition: 'fade',
                              imageDataUrl: png,
                            });
                            onNotify('Схема SmartArt добавлена на новый слайд PowerPoint.');
                          } catch {
                            onNotify('Не удалось экспортировать диаграмму на слайд.');
                          }
                        }}
                        className="inline-flex items-center gap-1 rounded bg-[#C43E1C] px-2 py-1 text-[11px] font-semibold text-white hover:bg-[#A63417]"
                      >
                        <FilePlus2 className="h-3 w-3" />
                        <span>Схему на слайд</span>
                      </button>
                    </div>
                  </div>
                )}

                {/* Grounded Google Search Citation Sources */}
                {msg.sources && msg.sources.length > 0 && (
                  <div className="mt-2 space-y-1 border-t border-current/10 pt-2">
                    <div className="flex items-center gap-1 text-[10px] font-semibold uppercase opacity-75">
                      <Globe className="h-3 w-3 text-[#107C41]" />
                      <span>Источники из поиска ({msg.sources.length})</span>
                    </div>
                    <div className="flex flex-wrap gap-1">
                      {msg.sources.slice(0, 5).map((src, idx) => (
                        <a
                          key={`${src.url}-${idx}`}
                          href={src.url}
                          target="_blank"
                          rel="noopener noreferrer"
                          className="inline-flex items-center gap-1 rounded border border-[#CBD5E1] bg-white px-2 py-0.5 text-[10px] font-medium text-[#185ABD] hover:bg-[#EFF6FF] max-w-full truncate"
                        >
                          <ExternalLink className="h-2.5 w-2.5 shrink-0" />
                          <span className="truncate">{src.title || src.url}</span>
                        </a>
                      ))}
                    </div>
                  </div>
                )}

                {/* Inline Gemini TTS Audio Player */}
                {ttsAudioByMsg[msg.id] && (
                  <div className="mt-2 rounded border border-[#CBD5E1] bg-white p-1.5">
                    <audio controls src={ttsAudioByMsg[msg.id]} className="h-8 w-full" />
                  </div>
                )}

                {/* Direct Document Command Execution Preview & Apply/Undo Card */}
                {msg.commandOps && msg.commandOps.length > 0 && (
                  <div
                    className={`mt-2 rounded border p-2 space-y-1.5 ${
                      darkChrome
                        ? 'border-[#1D4ED8]/60 bg-[#1E293B] text-[#E2E8F0]'
                        : 'border-[#BFDBFE] bg-[#EFF6FF] text-[#1E2430]'
                    }`}
                  >
                    <div className="flex items-center justify-between gap-2 text-[11px] font-semibold">
                      <span className="inline-flex items-center gap-1 text-[#185ABD] dark:text-[#60A5FA]">
                        <Wand2 className="h-3 w-3" />
                        <span>Операции в документе ({msg.commandOps.length})</span>
                      </span>
                      {msg.appliedOps && !msg.rolledBackOps && (
                        <span className="text-[10px] font-semibold text-[#107C41] dark:text-[#4ADE80]">
                          Применено ✓
                        </span>
                      )}
                      {msg.rolledBackOps && (
                        <span className="text-[10px] font-semibold text-[#B45309]">
                          Откачено
                        </span>
                      )}
                    </div>
                    <ul className="space-y-0.5 text-[11px] opacity-90">
                      {msg.commandOps.map((op, opIdx) => (
                        <li key={opIdx} className="truncate">
                          • {formatCommandSummary(op)}
                        </li>
                      ))}
                    </ul>
                    <div className="flex flex-wrap items-center gap-1.5 pt-1">
                      {(!msg.appliedOps || msg.rolledBackOps) && onExecuteCommandOps && (
                        <button
                          type="button"
                          onClick={() => {
                            onExecuteCommandOps(msg.commandOps!);
                            setMessages((prev) =>
                              prev.map((m) =>
                                m.id === msg.id ? { ...m, appliedOps: true, rolledBackOps: false } : m
                              )
                            );
                          }}
                          className="inline-flex items-center gap-1 rounded bg-[#185ABD] px-2 py-1 text-[11px] font-semibold text-white hover:bg-[#144A9C]"
                        >
                          <Check className="h-3 w-3" />
                          <span>Применить к документу</span>
                        </button>
                      )}
                      {msg.appliedOps && !msg.rolledBackOps && onUndoLastCommand && canUndoCommand && (
                        <button
                          type="button"
                          onClick={() => {
                            if (onUndoLastCommand()) {
                              setMessages((prev) =>
                                prev.map((m) =>
                                  m.id === msg.id ? { ...m, rolledBackOps: true } : m
                                )
                              );
                            }
                          }}
                          className="inline-flex items-center gap-1 rounded border border-[#CBD5E1] bg-white px-2 py-1 text-[11px] font-semibold text-[#334155] hover:bg-[#F1F5F9]"
                        >
                          <Undo2 className="h-3 w-3" />
                          <span>Откатить правки</span>
                        </button>
                      )}
                    </div>
                  </div>
                )}

                {msg.role === 'assistant' && msg.id !== 'welcome-ai' && msg.text.trim().length > 0 && (
                  <div className="mt-2 flex flex-wrap items-center gap-1.5 border-t border-current/10 pt-2">
                    {activeMode === 'word' && (
                      <button
                        type="button"
                        onClick={() => {
                          onInsertWordHtml(textToCleanHtml(msg.text));
                          onNotify('Ответ ИИ вставлен в документ OmniWord.');
                        }}
                        className="inline-flex items-center gap-1 rounded bg-[#185ABD] px-2 py-1 text-[11px] font-semibold text-white hover:bg-[#144A9C]"
                      >
                        <FilePlus2 className="h-3 w-3" />
                        <span>Вставить в Word</span>
                      </button>
                    )}

                    {msg.extractedFormula && (
                      <button
                        type="button"
                        onClick={() => {
                          onInsertExcelFormula(msg.extractedFormula!);
                          onNotify(`Формула ${msg.extractedFormula} вставлена в активную ячейку Excel.`);
                        }}
                        className="inline-flex items-center gap-1 rounded bg-[#107C41] px-2 py-1 text-[11px] font-semibold text-white hover:bg-[#0D6535]"
                      >
                        <Sparkles className="h-3 w-3" />
                        <span>Вставить {msg.extractedFormula.slice(0, 26)}</span>
                      </button>
                    )}

                    {msg.extractedTable && onInsertExcelTable && (
                      <button
                        type="button"
                        onClick={() => {
                          onInsertExcelTable(msg.extractedTable!);
                          onNotify(`Создан новый лист Excel с ИИ-таблицей (${msg.extractedTable!.length} строк).`);
                        }}
                        className="inline-flex items-center gap-1 rounded bg-[#107C41] px-2 py-1 text-[11px] font-semibold text-white hover:bg-[#0D6535]"
                      >
                        <FilePlus2 className="h-3 w-3" />
                        <span>Создать лист Excel ({msg.extractedTable.length} строк)</span>
                      </button>
                    )}

                    {msg.extractedDeck && onLoadSlideDeck && (
                      <button
                        type="button"
                        onClick={() => {
                          onLoadSlideDeck(msg.extractedDeck!);
                          onNotify(`ИИ-презентация из ${msg.extractedDeck!.length} слайдов загружена в OmniSlides.`);
                        }}
                        className="inline-flex items-center gap-1 rounded bg-[#C43E1C] px-2 py-1 text-[11px] font-semibold text-white hover:bg-[#A63417]"
                      >
                        <Sparkles className="h-3 w-3" />
                        <span>Загрузить презентацию ({msg.extractedDeck.length} сл.)</span>
                      </button>
                    )}

                    {msg.extractedSlide && (
                      <button
                        type="button"
                        onClick={() => {
                          onAppendSlide({
                            id: `ai-slide-${Date.now()}`,
                            title: msg.extractedSlide!.title,
                            subtitle: msg.extractedSlide!.subtitle,
                            body: msg.extractedSlide!.body,
                            notes: msg.extractedSlide!.notes,
                            layout: 'bullets',
                            transition: 'fade',
                          });
                          onNotify(`ИИ-слайд «${msg.extractedSlide!.title}» добавлен в презентацию.`);
                        }}
                        className="inline-flex items-center gap-1 rounded bg-[#C43E1C] px-2 py-1 text-[11px] font-semibold text-white hover:bg-[#A63417]"
                      >
                        <FilePlus2 className="h-3 w-3" />
                        <span>Добавить слайд</span>
                      </button>
                    )}

                    <button
                      type="button"
                      disabled={ttsBusyId === msg.id}
                      onClick={() => void handleSpeakMessage(msg.id, msg.text)}
                      className={`inline-flex items-center gap-1 rounded border px-2 py-1 text-[11px] disabled:opacity-50 ${
                        darkChrome
                          ? 'border-[#475569] hover:bg-[#334155]'
                          : 'border-[#CBD5E1] bg-white hover:bg-[#F1F5F9]'
                      }`}
                      title="Озвучить ответ нейронным голосом Gemini TTS"
                    >
                      <Volume2 className="h-3 w-3 text-[#185ABD]" />
                      <span>{ttsBusyId === msg.id ? 'Синтез...' : 'Озвучить'}</span>
                    </button>

                    <button
                      type="button"
                      onClick={() => {
                        void navigator.clipboard?.writeText(msg.text);
                        setCopiedId(msg.id);
                        window.setTimeout(() => setCopiedId(null), 1500);
                      }}
                      className={`inline-flex items-center gap-1 rounded border px-2 py-1 text-[11px] ${
                        darkChrome
                          ? 'border-[#475569] hover:bg-[#334155]'
                          : 'border-[#CBD5E1] bg-white hover:bg-[#F1F5F9]'
                      }`}
                    >
                      {copiedId === msg.id ? (
                        <Check className="h-3 w-3 text-[#16A34A]" />
                      ) : (
                        <ClipboardCopy className="h-3 w-3" />
                      )}
                      <span>{copiedId === msg.id ? 'Скопировано' : 'Копировать'}</span>
                    </button>
                  </div>
                )}
              </div>
            ))}

            {isLoading && (
              <div className="flex items-center gap-2 rounded-lg border border-[#BFDBFE] bg-[#EFF6FF] p-2.5 text-xs text-[#1E3A8A]">
                <Loader2 className="h-4 w-4 animate-spin shrink-0" />
                <span>
                  {settings.provider === 'gemini-free'
                    ? 'Gemini Free Tier генерирует ответ в реальном времени...'
                    : settings.provider === 'local-ai'
                      ? 'Локальный ИИ генерирует ответ...'
                      : 'Windows AI Copilot обрабатывает запрос...'}
                </span>
              </div>
            )}
          </div>
        </>
      )}

      {/* Input Composer + Multimodal AI Toolbar */}
      <form
        onSubmit={(e) => {
          e.preventDefault();
          void handleSend();
        }}
        className={`border-t p-2.5 space-y-2 ${
          darkChrome ? 'border-[#334155] bg-[#0F172A]' : 'border-[#E2E8F0] bg-[#F8FAFC]'
        }`}
      >
        <input
          ref={visionInputRef}
          type="file"
          accept="image/*"
          className="hidden"
          onChange={(e) => {
            const f = e.target.files?.[0];
            if (f) void handleVisionOcrUpload(f);
            e.target.value = '';
          }}
        />
        <div className="flex flex-wrap items-center gap-1.5 text-[11px]">
          <button
            type="button"
            onClick={() => setDirectCommandMode((v) => !v)}
            aria-pressed={directCommandMode}
            className={`inline-flex items-center gap-1 rounded border px-2 py-1 font-medium transition-colors ${
              directCommandMode
                ? 'border-[#185ABD] bg-[#EFF6FF] text-[#185ABD] font-semibold'
                : darkChrome
                  ? 'border-[#475569] bg-[#1E293B] text-[#CBD5E1] hover:bg-[#334155]'
                  : 'border-[#CBD5E1] bg-white text-[#334155] hover:bg-[#F1F5F9]'
            }`}
            title="В этом режиме ИИ выполняет ваши указания прямо внутри открытых документов Word, Excel и PowerPoint"
          >
            <Zap className="h-3 w-3" aria-hidden="true" />
            <span>Команды в документ</span>
          </button>
          {directCommandMode && (
            <button
              type="button"
              onClick={() => setAutoApplyCommands((v) => !v)}
              aria-pressed={autoApplyCommands}
              className={`inline-flex items-center gap-1 rounded border px-2 py-1 font-medium transition-colors ${
                autoApplyCommands
                  ? 'border-[#107C41] bg-[#ECFDF5] text-[#107C41] font-semibold'
                  : darkChrome
                    ? 'border-[#475569] bg-[#1E293B] text-[#CBD5E1]'
                    : 'border-[#CBD5E1] bg-white text-[#475569]'
              }`}
              title="Автоматически применять операции без лишнего клика (с кнопкой отката)"
            >
              <span>{autoApplyCommands ? 'Авто-правка: ВКЛ' : 'Авто-правка: Предпросмотр'}</span>
            </button>
          )}
          <button
            type="button"
            onClick={() => setUseWebSearch((v) => !v)}
            aria-pressed={useWebSearch}
            className={`inline-flex items-center gap-1 rounded border px-2 py-1 font-medium transition-colors ${
              useWebSearch
                ? 'border-[#107C41] bg-[#DCFCE7] text-[#166534] font-semibold'
                : darkChrome
                  ? 'border-[#475569] bg-[#1E293B] text-[#CBD5E1] hover:bg-[#334155]'
                  : 'border-[#CBD5E1] bg-white text-[#334155] hover:bg-[#F1F5F9]'
            }`}
            title="Включить поиск актуальных фактов в Google Search с цитатами"
          >
            <Globe className="h-3 w-3" aria-hidden="true" />
            <span>Поиск</span>
          </button>
          <button
            type="button"
            disabled={isLoading}
            onClick={() => visionInputRef.current?.click()}
            className={`inline-flex items-center gap-1 rounded border px-2 py-1 font-medium transition-colors disabled:opacity-50 ${
              darkChrome
                ? 'border-[#475569] bg-[#1E293B] text-[#CBD5E1] hover:bg-[#334155]'
                : 'border-[#CBD5E1] bg-white text-[#334155] hover:bg-[#F1F5F9]'
            }`}
            title="Загрузить фото, скан, чек или скриншот — Gemini Vision OCR превратит в текст Word, таблицу Excel или слайд"
          >
            <ImagePlus className="h-3 w-3 text-[#185ABD]" aria-hidden="true" />
            <span>OCR</span>
          </button>
          <button
            type="button"
            disabled={isLoading}
            onClick={() => void handleToggleVoiceMic()}
            aria-pressed={isRecording}
            className={`inline-flex items-center gap-1 rounded border px-2 py-1 font-medium transition-colors disabled:opacity-50 ${
              isRecording
                ? 'border-[#DC2626] bg-[#FEE2E2] text-[#B91C1C] font-semibold'
                : darkChrome
                  ? 'border-[#475569] bg-[#1E293B] text-[#CBD5E1] hover:bg-[#334155]'
                  : 'border-[#CBD5E1] bg-white text-[#334155] hover:bg-[#F1F5F9]'
            }`}
            title="Голосовая диктовка через Gemini Transcribe"
          >
            {isRecording ? (
              <MicOff className="h-3 w-3" aria-hidden="true" />
            ) : (
              <Mic className="h-3 w-3 text-[#C43E1C]" aria-hidden="true" />
            )}
            <span>{isRecording ? 'Стоп' : 'Голос'}</span>
          </button>
        </div>

        <div className="flex items-end gap-1.5">
          <textarea
            value={input}
            onChange={(e) => setInput(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter' && !e.shiftKey) {
                e.preventDefault();
                void handleSend();
              }
            }}
            rows={2}
            placeholder={
              directCommandMode
                ? activeMode === 'excel'
                  ? 'Дайте указание для Excel (напр. «в D7 поставь =SUM(D2:D6), переименуй лист»)...'
                  : activeMode === 'powerpoint'
                    ? 'Дайте указание для Slides (напр. «смени тему на тёмную и добавь слайд рисков»)...'
                    : 'Дайте указание для Word (напр. «замени ... на ...» или «добавь раздел Выводы»)...'
                : 'Задайте вопрос, включите Поиск или надиктуйте голосом...'
            }
            className={`flex-1 resize-none rounded border px-2.5 py-1.5 text-xs focus:outline-none focus:border-[#185ABD] ${
              darkChrome
                ? 'border-[#475569] bg-[#1E293B] text-white placeholder:text-[#94A3B8]'
                : 'border-[#CBD5E1] bg-white text-[#1E2430]'
            }`}
          />
          <button
            type="submit"
            disabled={isLoading || !input.trim()}
            aria-label="Отправить запрос ИИ"
            className="inline-flex h-9 w-9 items-center justify-center rounded bg-[#185ABD] text-white hover:bg-[#144A9C] disabled:opacity-45 shrink-0"
          >
            <Send className="h-4 w-4" aria-hidden="true" />
          </button>
        </div>
      </form>
    </aside>
  );
}
