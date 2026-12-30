import {
  detectNativeLocalAiEngines,
  invokeLocalAiViaRust,
  isNativeTauriRuntime,
  launchWindowsCopilotViaRust,
  type NativeLocalAiEngineStatus,
} from './nativeBridge';

import type { SlideDocumentItem } from '../utils/openXmlCodecs';
import { parseAiCommandEnvelope, type DocumentCommandOp } from '../utils/aiDocumentActions';

export type AiProviderId = 'gemini-free' | 'local-ai' | 'windows-copilot';

export interface AiCopilotSettings {
  provider: AiProviderId;
  geminiModel: 'gemini-helium' | 'gemini-3.5-flash-lite';
  localEndpoint: string;
  localModel: string;
  windowsFoundryEndpoint: string;
  windowsFoundryModel: string;
  autoFallbackToGemini: boolean;
}

export interface AiWebSource {
  url: string;
  title?: string;
}

export interface AiChatMessage {
  id: string;
  role: 'user' | 'assistant';
  text: string;
  providerLabel?: string;
  sources?: AiWebSource[];
  extractedFormula?: string;
  extractedTable?: string[][];
  extractedMermaid?: string;
  extractedSlide?: { title: string; subtitle: string; body: string; notes: string };
  extractedDeck?: SlideDocumentItem[];
  commandOps?: DocumentCommandOp[];
  appliedOps?: boolean;
  rolledBackOps?: boolean;
}

export const AI_SETTINGS_STORAGE_KEY = 'omnioffice_ai_copilot_settings_v1';

export const DEFAULT_AI_SETTINGS: AiCopilotSettings = {
  // Default priority: Free Tier Gemini using this attached account
  provider: 'gemini-free',
  geminiModel: 'gemini-helium',
  localEndpoint: 'http://127.0.0.1:11434',
  localModel: 'llama3.2',
  windowsFoundryEndpoint: 'http://127.0.0.1:5272',
  windowsFoundryModel: 'Phi-3.5-mini-instruct-generic-cpu',
  autoFallbackToGemini: true,
};

export function loadAiSettings(): AiCopilotSettings {
  try {
    const raw = window.localStorage.getItem(AI_SETTINGS_STORAGE_KEY);
    if (!raw) return DEFAULT_AI_SETTINGS;
    const parsed = JSON.parse(raw) as Partial<AiCopilotSettings>;
    return { ...DEFAULT_AI_SETTINGS, ...parsed };
  } catch {
    return DEFAULT_AI_SETTINGS;
  }
}

export function saveAiSettings(settings: AiCopilotSettings) {
  try {
    window.localStorage.setItem(AI_SETTINGS_STORAGE_KEY, JSON.stringify(settings));
  } catch {
    // Ignore storage errors
  }
}

export function isLoopbackEndpoint(urlStr: string): boolean {
  try {
    const u = new URL(urlStr.trim());
    return (
      u.protocol === 'http:' &&
      (u.hostname === '127.0.0.1' || u.hostname === 'localhost')
    );
  } catch {
    return false;
  }
}

export async function fetchGeminiServerStatus(): Promise<{
  geminiReady: boolean;
  defaultModel: string;
  availableFreeModels: string[];
}> {
  try {
    const res = await fetch('/api/ai/status');
    if (!res.ok) throw new Error('status error');
    return (await res.json()) as {
      geminiReady: boolean;
      defaultModel: string;
      availableFreeModels: string[];
    };
  } catch {
    return {
      geminiReady: false,
      defaultModel: 'gemini-helium',
      availableFreeModels: ['gemini-helium', 'gemini-3.5-flash-lite'],
    };
  }
}

export async function probeLocalAiEngines(): Promise<NativeLocalAiEngineStatus[]> {
  if (isNativeTauriRuntime()) {
    const nativeList = await detectNativeLocalAiEngines();
    if (nativeList) return nativeList;
  }

  // Browser preview probe against standard local loopback servers (graceful timeout)
  const targets = [
    { id: 'ollama', name: 'Ollama (Локальные LLM)', endpoint: 'http://127.0.0.1:11434', path: '/api/tags', kind: 'ollama' },
    { id: 'windows-foundry', name: 'Windows AI Foundry Local / Phi Silica', endpoint: 'http://127.0.0.1:5272', path: '/v1/models', kind: 'openai' },
    { id: 'lm-studio', name: 'LM Studio (OpenAI API)', endpoint: 'http://127.0.0.1:1234', path: '/v1/models', kind: 'openai' },
    { id: 'llamacpp', name: 'llama.cpp Server', endpoint: 'http://127.0.0.1:8080', path: '/v1/models', kind: 'openai' },
  ];

  const results = await Promise.all(
    targets.map(async (t) => {
      const controller = new AbortController();
      const timer = window.setTimeout(() => controller.abort(), 900);
      try {
        const res = await fetch(`${t.endpoint}${t.path}`, { signal: controller.signal });
        window.clearTimeout(timer);
        if (!res.ok) {
          return { id: t.id, name: t.name, endpoint: t.endpoint, available: false, detectedModels: [] };
        }
        const data = (await res.json()) as {
          models?: Array<{ name?: string }>;
          data?: Array<{ id?: string }>;
        };
        const detectedModels =
          t.kind === 'ollama'
            ? (data.models || []).map((m) => m.name || '').filter(Boolean)
            : (data.data || []).map((m) => m.id || '').filter(Boolean);
        return { id: t.id, name: t.name, endpoint: t.endpoint, available: true, detectedModels };
      } catch {
        window.clearTimeout(timer);
        return { id: t.id, name: t.name, endpoint: t.endpoint, available: false, detectedModels: [] };
      }
    })
  );

  return results;
}

function buildSystemPrompt(mode: 'word' | 'excel' | 'powerpoint'): string {
  if (mode === 'excel') {
    return 'Ты встроенный ИИ-аналитик OmniExcel (450+ формул на базе HyperFormula + Excel 365 EN/RU: SUM/СУММ, SUMIFS, XLOOKUP/ПРОСМОТРX, XMATCH, LET/ПУСТЬ, SEQUENCE, TAKE, DROP, VSTACK, UNIQUE/УНИК, SORT/СОРТ, FILTER/ФИЛЬТР, VLOOKUP/ВПР, INDEX, MATCH, PMT/ПЛТ, XNPV, XIRR, MDETERM, MMULT, SLOPE, INTERCEPT, FORECAST, CORREL, T.DIST, BINOM.DIST, POISSON.DIST, DATEDIF, YEARFRAC, ERF, BITAND, ROMAN, CONVERT, TEXTSPLIT, WORKDAY). Если просят формулу, выведи её первой строкой начиная с "=". Если просят таблицу — верни Markdown-таблицу с разделителем "|". Отвечай на русском языке.';
  }
  if (mode === 'powerpoint') {
    return 'Ты встроенный ИИ-дизайнер OmniSlides. Если просят создать презентацию в JSON — верни валидный JSON-массив [{"title","subtitle","body","layout","notes"}] (layout: "title"|"bullets"|"metrics"|"table"|"timeline"|"chart"). Для "table" строки body разделяй через "|". Если один слайд — используй формат:\nЗАГОЛОВОК: ...\nПОДЗАГОЛОВОК: ...\nТЕЗИСЫ:\n• ...\n• ...\n• ...\nЗАМЕТКИ: ...';
  }
  return 'Ты встроенный ИИ-ассистент OmniWord. Отвечай на русском языке, выдавая готовый текст или простой HTML (h2, p, ul, table) без markdown-ограждений ```.';
}

async function callLoopbackAi(
  endpoint: string,
  model: string,
  systemPrompt: string,
  userPrompt: string
): Promise<string> {
  if (!isLoopbackEndpoint(endpoint)) {
    throw new Error('Разрешены только локальные адреса http://127.0.0.1:... или http://localhost:...');
  }

  if (isNativeTauriRuntime()) {
    return invokeLocalAiViaRust({ endpoint, model, systemPrompt, userPrompt });
  }

  const normalized = endpoint.trim().replace(/\/+$/, '');
  const isOllama = normalized.includes(':11434') && !normalized.includes('/v1');
  const url = isOllama ? `${normalized}/api/chat` : `${normalized}/v1/chat/completions`;
  const res = await fetch(url, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      model,
      stream: false,
      messages: [
        { role: 'system', content: systemPrompt },
        { role: 'user', content: userPrompt },
      ],
    }),
  });
  if (!res.ok) {
    throw new Error(`Локальный ИИ вернул HTTP ${res.status}. Проверьте, запущен ли сервер (${normalized}) и загружена ли модель «${model}».`);
  }
  const data = (await res.json()) as {
    message?: { content?: string };
    choices?: Array<{ message?: { content?: string } }>;
  };
  const answer = data.message?.content || data.choices?.[0]?.message?.content;
  if (!answer) throw new Error('Локальный ИИ вернул пустой ответ.');
  return answer.trim();
}

export function extractExcelFormulaFromAnswer(text: string): string | undefined {
  const lines = text.split('\n').map((l) => l.trim().replace(/^`|`$/g, ''));
  for (const line of lines) {
    if (/^=[A-ZА-Я0-9_]+\s*\(/i.test(line)) {
      return line;
    }
  }
  const inline = /(=[A-Z][A-Z0-9_]*\([^`\n]+\))/i.exec(text);
  return inline?.[1];
}

export function extractExcelTableFromAnswer(text: string): string[][] | undefined {
  const lines = text.split('\n').map((l) => l.trim());
  const pipeLines = lines.filter((l) => l.includes('|') && l.split('|').length >= 3);
  if (pipeLines.length < 2) return undefined;
  const rows: string[][] = [];
  for (const line of pipeLines) {
    // Skip markdown alignment separator rows like | --- | :---: |
    const stripped = line.replace(/^\|/, '').replace(/\|$/, '');
    const cells = stripped.split('|').map((c) => c.trim());
    if (cells.every((c) => /^:?-{2,}:?$/.test(c) || c === '')) continue;
    if (cells.length >= 2 && cells.some((c) => c.length > 0)) {
      rows.push(cells);
    }
  }
  return rows.length >= 2 ? rows : undefined;
}

const VALID_SLIDE_LAYOUTS = new Set<NonNullable<SlideDocumentItem['layout']>>([
  'title',
  'bullets',
  'two-col',
  'metrics',
  'table',
  'timeline',
  'chart',
]);

export function extractSlideDeckFromAnswer(text: string): SlideDocumentItem[] | undefined {
  const jsonBlock =
    /```(?:json)?\s*(\[[\s\S]*?\])\s*```/i.exec(text)?.[1] ||
    /(\[\s*\{[\s\S]*\}\s*\])/.exec(text)?.[1];
  if (!jsonBlock) return undefined;
  try {
    const parsed = JSON.parse(jsonBlock) as unknown;
    if (!Array.isArray(parsed) || parsed.length < 2) return undefined;
    const slides: SlideDocumentItem[] = [];
    for (let i = 0; i < parsed.length && i < 12; i++) {
      const item = parsed[i] as Record<string, unknown>;
      if (!item || typeof item !== 'object') continue;
      const title = String(item.title || '').trim();
      if (!title) continue;
      const rawLayoutStr = String(item.layout || 'bullets').trim().toLowerCase();
      const normalizedLayout = (rawLayoutStr === 'kpi' ? 'metrics' : rawLayoutStr) as NonNullable<
        SlideDocumentItem['layout']
      >;
      const layout: NonNullable<SlideDocumentItem['layout']> = VALID_SLIDE_LAYOUTS.has(
        normalizedLayout
      )
        ? normalizedLayout
        : 'bullets';
      slides.push({
        id: `ai-deck-${Date.now()}-${i}`,
        title,
        subtitle: String(item.subtitle || 'Сгенерировано ИИ OmniOffice').trim(),
        body: String(item.body || '• Тезис 1\n• Тезис 2').trim(),
        notes: String(item.notes || '').trim(),
        layout,
        transition: 'fade',
      });
    }
    return slides.length >= 2 ? slides : undefined;
  } catch {
    return undefined;
  }
}

export function extractSlideFromAnswer(
  text: string
): { title: string; subtitle: string; body: string; notes: string } | undefined {
  const titleM = /ЗАГОЛОВОК:\s*(.+)/i.exec(text);
  if (!titleM) return undefined;
  const subM = /ПОДЗАГОЛОВОК:\s*(.+)/i.exec(text);
  const notesM = /ЗАМЕТКИ:\s*([\s\S]+)/i.exec(text);
  const bodyM = /ТЕЗИСЫ:\s*([\s\S]*?)(?:ЗАМЕТКИ:|$)/i.exec(text);
  return {
    title: titleM[1].trim(),
    subtitle: subM ? subM[1].trim() : 'Сгенерировано ИИ OmniOffice',
    body: bodyM ? bodyM[1].trim() : '• Ключевой тезис 1\n• Ключевой тезис 2',
    notes: notesM ? notesM[1].trim() : '',
  };
}

export function extractMermaidFromAnswer(text: string): string | undefined {
  const block = /```mermaid\s*([\s\S]*?)```/i.exec(text)?.[1]?.trim();
  if (block && block.length >= 10) return block;
  const trimmed = text.trim();
  if (/^(graph|flowchart|sequenceDiagram|gantt|pie|mindmap|classDiagram|stateDiagram)/i.test(trimmed)) {
    return trimmed;
  }
  return undefined;
}

export async function runOfficeAiAssist(params: {
  settings: AiCopilotSettings;
  mode: 'word' | 'excel' | 'powerpoint';
  action: string;
  prompt: string;
  documentContext: string;
  history: Array<{ role: 'user' | 'assistant'; text: string }>;
  useWebSearch?: boolean;
}): Promise<{ answer: string; providerLabel: string; sources?: AiWebSource[] }> {
  const { settings, mode, action, prompt, documentContext, history, useWebSearch = false } = params;

  const callGeminiServer = async () => {
    const res = await fetch('/api/ai/office-assist', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        mode,
        action,
        prompt,
        documentContext,
        model: settings.geminiModel,
        history,
        useWebSearch,
      }),
    });
    const data = (await res.json()) as {
      answer?: string;
      error?: string;
      model?: string;
      sources?: AiWebSource[];
    };
    if (!res.ok || !data.answer) {
      throw new Error(data.error || 'Не удалось получить ответ от Gemini.');
    }
    return {
      answer: data.answer,
      providerLabel: `Gemini Free Tier (${data.model || settings.geminiModel})${useWebSearch ? ' + Поиск' : ''}`,
      sources: data.sources || [],
    };
  };

  if (settings.provider === 'gemini-free') {
    return callGeminiServer();
  }

  const systemPrompt = buildSystemPrompt(mode);
  const fullUserPrompt = documentContext
    ? `Контекст документа (${mode.toUpperCase()}):\n${documentContext.slice(0, 8000)}\n\nЗадача:\n${prompt}`
    : prompt;

  if (settings.provider === 'local-ai') {
    try {
      const answer = await callLoopbackAi(
        settings.localEndpoint,
        settings.localModel,
        systemPrompt,
        fullUserPrompt
      );
      return {
        answer,
        providerLabel: `Локальный ИИ (${settings.localModel})`,
      };
    } catch (localErr) {
      if (settings.autoFallbackToGemini) {
        const fb = await callGeminiServer();
        return {
          answer: fb.answer,
          providerLabel: `${fb.providerLabel} (авто-резерв: локальный ИИ офлайн)`,
        };
      }
      throw localErr;
    }
  }

  // Windows AI Copilot (Windows AI Foundry Local / Phi Silica ONNX endpoint)
  try {
    const answer = await callLoopbackAi(
      settings.windowsFoundryEndpoint,
      settings.windowsFoundryModel,
      systemPrompt,
      fullUserPrompt
    );
    return {
      answer,
      providerLabel: `Windows AI Foundry (${settings.windowsFoundryModel})`,
    };
  } catch (winErr) {
    if (settings.autoFallbackToGemini) {
      const fb = await callGeminiServer();
      return {
        answer: fb.answer,
        providerLabel: `${fb.providerLabel} (авто-резерв: Windows AI Foundry офлайн)`,
      };
    }
    throw winErr;
  }
}

export async function runOfficeAiAssistStream(params: {
  settings: AiCopilotSettings;
  mode: 'word' | 'excel' | 'powerpoint';
  action: string;
  prompt: string;
  documentContext: string;
  history: Array<{ role: 'user' | 'assistant'; text: string }>;
  useWebSearch?: boolean;
  onDelta: (accumulatedText: string) => void;
}): Promise<{ answer: string; providerLabel: string; sources?: AiWebSource[] }> {
  // Local AI & Windows AI use direct request path
  if (params.settings.provider !== 'gemini-free') {
    const res = await runOfficeAiAssist(params);
    params.onDelta(res.answer);
    return res;
  }

  const res = await fetch('/api/ai/office-assist-stream', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      mode: params.mode,
      action: params.action,
      prompt: params.prompt,
      documentContext: params.documentContext,
      model: params.settings.geminiModel,
      history: params.history,
      useWebSearch: Boolean(params.useWebSearch),
    }),
  });

  if (!res.ok || !res.body) {
    const fallback = await runOfficeAiAssist(params);
    params.onDelta(fallback.answer);
    return fallback;
  }

  const reader = res.body.getReader();
  const decoder = new TextDecoder();
  let buffer = '';
  let accumulated = '';
  let sources: AiWebSource[] = [];
  let usedModel = params.settings.geminiModel;

  while (true) {
    const { done, value } = await reader.read();
    if (done) break;
    buffer += decoder.decode(value, { stream: true });
    const events = buffer.split('\n\n');
    buffer = events.pop() ?? '';
    for (const rawEvt of events) {
      const dataLine = rawEvt
        .split('\n')
        .find((l) => l.startsWith('data: '));
      if (!dataLine) continue;
      try {
        const parsed = JSON.parse(dataLine.slice(6)) as {
          type?: string;
          text?: string;
          answer?: string;
          model?: string;
          sources?: AiWebSource[];
          error?: string;
        };
        if (parsed.type === 'delta' && parsed.text) {
          accumulated += parsed.text;
          params.onDelta(accumulated);
        } else if (parsed.type === 'done') {
          if (parsed.answer) accumulated = parsed.answer;
          if (parsed.model) usedModel = parsed.model as typeof usedModel;
          if (Array.isArray(parsed.sources)) sources = parsed.sources;
        } else if (parsed.type === 'error') {
          throw new Error(parsed.error || 'Ошибка потоковой генерации Gemini.');
        }
      } catch (e) {
        if (e instanceof Error && !e.message.includes('JSON')) throw e;
      }
    }
  }

  return {
    answer: accumulated.trim(),
    providerLabel: `Gemini Free Tier (${usedModel})${params.useWebSearch ? ' + Поиск' : ''}`,
    sources,
  };
}

export async function runVisionOcrAssist(params: {
  imageBase64: string;
  mimeType: string;
  targetMode: 'word' | 'excel' | 'powerpoint';
  instruction?: string;
}): Promise<{ answer: string; providerLabel: string }> {
  const res = await fetch('/api/ai/vision-ocr', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(params),
  });
  const data = (await res.json()) as { answer?: string; error?: string; model?: string };
  if (!res.ok || !data.answer) {
    throw new Error(data.error || 'Ошибка распознавания изображения.');
  }
  return {
    answer: data.answer,
    providerLabel: `Gemini Vision OCR (${data.model || 'gemini-helium'})`,
  };
}

export async function synthesizeGeminiSpeech(params: {
  text: string;
  voice?: 'Kore' | 'Puck' | 'Charon' | 'Fenrir' | 'Zephyr';
  style?: string;
}): Promise<{ audioDataUrl: string; audioBase64: string; mimeType: string }> {
  const res = await fetch('/api/ai/tts', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(params),
  });
  const data = (await res.json()) as {
    audioBase64?: string;
    mimeType?: string;
    error?: string;
  };
  if (!res.ok || !data.audioBase64) {
    throw new Error(data.error || 'Не удалось синтезировать речь через Gemini TTS.');
  }
  const mime = data.mimeType || 'audio/wav';
  return {
    audioBase64: data.audioBase64,
    mimeType: mime,
    audioDataUrl: `data:${mime};base64,${data.audioBase64}`,
  };
}

export async function transcribeAudioWithGemini(params: {
  audioBase64: string;
  mimeType: string;
  instruction?: string;
}): Promise<{ transcript: string }> {
  const res = await fetch('/api/ai/transcribe', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(params),
  });
  const data = (await res.json()) as { transcript?: string; error?: string };
  if (!res.ok || !data.transcript) {
    throw new Error(data.error || 'Не удалось расшифровать аудиозапись.');
  }
  return { transcript: data.transcript };
}

export async function runAiDocumentCommand(params: {
  settings: AiCopilotSettings;
  mode: 'word' | 'excel' | 'powerpoint';
  instruction: string;
  documentContext: string;
  crossSuiteContext?: { word?: string; excel?: string; slides?: string };
  history: Array<{ role: 'user' | 'assistant'; text: string }>;
}): Promise<{ reply: string; operations: DocumentCommandOp[]; providerLabel: string }> {
  const { settings, mode, instruction, documentContext, crossSuiteContext, history } = params;

  const callServerCommand = async () => {
    const res = await fetch('/api/ai/document-command', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        mode,
        instruction,
        documentContext,
        crossSuiteContext,
        model: settings.geminiModel,
        history,
      }),
    });
    const data = (await res.json()) as {
      reply?: string;
      operations?: unknown[];
      model?: string;
      error?: string;
    };
    if (!res.ok) {
      throw new Error(data.error || 'Не удалось выполнить ИИ-команду документа.');
    }
    const envelope = parseAiCommandEnvelope({ reply: data.reply, operations: data.operations });
    return {
      reply: envelope.reply,
      operations: envelope.operations,
      providerLabel: `Gemini Agent (${data.model || settings.geminiModel}) · Команды`,
    };
  };

  if (settings.provider === 'gemini-free') {
    return callServerCommand();
  }

  // Loopback local AI fallback supporting structured command JSON
  const endpoint =
    settings.provider === 'local-ai' ? settings.localEndpoint : settings.windowsFoundryEndpoint;
  const model =
    settings.provider === 'local-ai' ? settings.localModel : settings.windowsFoundryModel;

  const commandSysPrompt =
    'Ты агент OmniOffice. Верни ТОЛЬКО валидный JSON {"reply":"краткий отчёт","operations":[{"type":"..."}]}. Поддерживаемые type: word_replace_text, word_replace_html, word_append_html, word_apply_redlines, excel_set_cells, excel_add_sheet, excel_rename_sheet, slides_update_active, slides_add_slide, slides_replace_deck, slides_set_theme, switch_module.';
  const userPrompt = `Редактор: ${mode.toUpperCase()}\nДокумент:\n${documentContext.slice(0, 6000)}\n\nКоманда:\n${instruction}`;

  try {
    const raw = await callLoopbackAi(endpoint, model, commandSysPrompt, userPrompt);
    const envelope = parseAiCommandEnvelope(raw);
    return {
      reply: envelope.reply,
      operations: envelope.operations,
      providerLabel: `${settings.provider === 'local-ai' ? 'Локальный ИИ' : 'Windows AI'} (${model}) · Команды`,
    };
  } catch (err) {
    if (settings.autoFallbackToGemini) {
      const fb = await callServerCommand();
      return {
        ...fb,
        providerLabel: `${fb.providerLabel} (авто-резерв)`,
      };
    }
    throw err;
  }
}

export async function handoffToWindowsCopilotApp(promptWithContext: string): Promise<string> {
  try {
    if (navigator.clipboard?.writeText) {
      await navigator.clipboard.writeText(promptWithContext);
    }
  } catch {
    // Ignore clipboard rejection
  }
  if (isNativeTauriRuntime()) {
    return launchWindowsCopilotViaRust();
  }
  return 'Контекст документа и запрос скопированы в буфер обмена. Нажмите Win+C на Windows 11 и вставьте (Ctrl+V) в Windows Copilot — или используйте встроенный Gemini Free Tier прямо здесь.';
}
