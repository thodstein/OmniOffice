import 'dotenv/config';
import express from 'express';
import http from 'http';
import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';
import JSZip from 'jszip';
import { GoogleGenAI } from '@google/genai';
import { WebSocketServer, WebSocket } from 'ws';
import { z } from 'zod';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const PORT = 3000;
const app = express();
app.use(express.json({ limit: '16mb' }));

let sharedAiClient: GoogleGenAI | null = null;
let sharedAudioAiClient: GoogleGenAI | null = null;

function getAiClient(): GoogleGenAI {
  const apiKey = process.env.GEMINI_API_KEY;
  if (!apiKey) {
    throw new Error('Не задан GEMINI_API_KEY в настройках окружения.');
  }
  if (!sharedAiClient) {
    sharedAiClient = new GoogleGenAI({
      apiKey,
      httpOptions: { headers: { 'User-Agent': 'aistudio-build' } },
    });
  }
  return sharedAiClient;
}

function getAudioAiClient(): GoogleGenAI {
  const apiKey = process.env.GEMINI_API_KEY;
  if (!apiKey) {
    throw new Error('Не задан GEMINI_API_KEY в настройках окружения.');
  }
  if (!sharedAudioAiClient) {
    sharedAudioAiClient = new GoogleGenAI({
      apiKey,
      apiVersion: 'v1beta',
      httpOptions: { headers: { 'User-Agent': 'aistudio-build' } },
    });
  }
  return sharedAudioAiClient;
}

function extractCitationSources(
  steps: unknown
): Array<{ url: string; title?: string }> {
  const seen = new Set<string>();
  const sources: Array<{ url: string; title?: string }> = [];
  if (!Array.isArray(steps)) return sources;
  for (const step of steps as Array<{
    type?: string;
    content?: Array<{
      type?: string;
      annotations?: Array<{ type?: string; url?: string; title?: string }>;
    }>;
  }>) {
    if (step?.type !== 'model_output') continue;
    for (const block of step.content ?? []) {
      if (block?.type !== 'text') continue;
      for (const ann of block.annotations ?? []) {
        if (ann?.type === 'url_citation' && ann.url && !seen.has(ann.url)) {
          seen.add(ann.url);
          sources.push({ url: ann.url, title: ann.title });
        }
      }
    }
  }
  return sources;
}

function formatGeminiError(err: unknown): { status: number; message: string } {
  const raw = err instanceof Error ? err.message : String(err);
  if (raw.includes('PERMISSION_DENIED') || raw.includes('API_KEY_INVALID')) {
    return {
      status: 403,
      message: 'Ошибка доступа к Gemini API. Проверьте ключ API в панели Settings > Secrets.',
    };
  }
  if (raw.includes('RESOURCE_EXHAUSTED') || raw.includes('429')) {
    return {
      status: 429,
      message: 'Превышен лимит запросов к Gemini API. Повторите попытку позже или выберите ключ с биллингом в Settings > Secrets.',
    };
  }
  return {
    status: 500,
    message: raw || 'Внутренняя ошибка при обращении к Gemini API.',
  };
}

const SAFE_SOURCE_DIRS = ['src', 'src-tauri', 'public', 'OmniOffice', '.github', 'scripts'];
const SAFE_ROOT_FILES = [
  'index.html',
  'package.json',
  'server.ts',
  'tsconfig.json',
  'vite.config.ts',
  'build-windows.ps1',
  'build-android.sh',
  '.env.example',
  '.gitignore',
  'metadata.json',
  'README.md',
  'LICENSE',
];

function addDirectoryToZip(zip: JSZip, rootDir: string, relDir: string) {
  const fullDir = path.join(rootDir, relDir);
  if (!fs.existsSync(fullDir)) return;
  const entries = fs.readdirSync(fullDir, { withFileTypes: true });
  for (const entry of entries) {
    if (entry.name === 'target' || entry.name === 'gen') continue;
    if (entry.name.startsWith('.env') && entry.name !== '.env.example') continue;
    const relPath = path.posix.join(relDir, entry.name);
    const fullPath = path.join(fullDir, entry.name);
    if (entry.isDirectory()) {
      addDirectoryToZip(zip, rootDir, relPath);
    } else if (entry.isFile()) {
      zip.file(relPath, fs.readFileSync(fullPath));
    }
  }
}

app.get('/api/health', (_req, res) => {
  res.json({
    status: 'ok',
    service: 'omnioffice-architect',
    version: '2.0.0',
    features: ['lan-sync-ws', 'ai-agent-interactions', 'vault-v2'],
  });
});

const GITHUB_REPO_RE = /^[A-Za-z0-9._-]{1,64}\/[A-Za-z0-9._-]{1,64}$/;

app.get('/api/releases/latest', async (req, res) => {
  const rawRepo = typeof req.query.repo === 'string' ? req.query.repo.trim() : '';
  const cleanedRepo = rawRepo
    .replace(/^https?:\/\/github\.com\//i, '')
    .replace(/\.git$/i, '')
    .replace(/\/+$/, '');

  if (!GITHUB_REPO_RE.test(cleanedRepo)) {
    res.status(400).json({
      error: 'Укажите корректный репозиторий GitHub в формате owner/repo.',
    });
    return;
  }

  try {
    const apiUrl = `https://api.github.com/repos/${cleanedRepo}/releases/latest`;
    const ghRes = await fetch(apiUrl, {
      headers: {
        Accept: 'application/vnd.github+json',
        'User-Agent': 'OmniOffice-AutoUpdater/1.1.0',
      },
      signal: AbortSignal.timeout(10000),
    });

    if (ghRes.status === 404) {
      res.status(200).json({
        found: false,
        message: `В репозитории ${cleanedRepo} пока нет опубликованных релизов. Запустите workflow во вкладке Actions.`,
        repo: cleanedRepo,
      });
      return;
    }

    if (!ghRes.ok) {
      res.status(ghRes.status).json({
        error: `GitHub API вернул статус ${ghRes.status}. Проверьте имя репозитория и его доступность.`,
      });
      return;
    }

    const data = (await ghRes.json()) as {
      tag_name?: string;
      name?: string;
      body?: string;
      published_at?: string;
      html_url?: string;
      prerelease?: boolean;
      assets?: Array<{
        name?: string;
        size?: number;
        browser_download_url?: string;
        content_type?: string;
      }>;
    };

    const safeAssets = Array.isArray(data.assets)
      ? data.assets
          .filter(
            (a) =>
              typeof a.name === 'string' &&
              typeof a.browser_download_url === 'string' &&
              a.browser_download_url.startsWith('https://github.com/')
          )
          .map((a) => ({
            name: String(a.name),
            size: Number(a.size || 0),
            downloadUrl: String(a.browser_download_url),
            contentType: String(a.content_type || ''),
          }))
      : [];

    res.json({
      repo: cleanedRepo,
      tagName: data.tag_name || '',
      version: (data.tag_name || '').replace(/^v/i, ''),
      name: data.name || data.tag_name || 'Release',
      notes: data.body || '',
      publishedAt: data.published_at || '',
      htmlUrl:
        typeof data.html_url === 'string' && data.html_url.startsWith('https://github.com/')
          ? data.html_url
          : `https://github.com/${cleanedRepo}/releases`,
      prerelease: Boolean(data.prerelease),
      assets: safeAssets,
    });
  } catch (err) {
    res.status(502).json({
      error: err instanceof Error ? err.message : 'Не удалось проверить релизы на GitHub.',
    });
  }
});

app.get('/api/releases/sha256sums', async (req, res) => {
  const rawUrl = typeof req.query.url === 'string' ? req.query.url.trim() : '';
  let parsed: URL;
  try {
    parsed = new URL(rawUrl);
  } catch {
    res.status(400).json({ error: 'Некорректный URL SHA256SUMS.txt.' });
    return;
  }

  const allowedHost =
    parsed.protocol === 'https:' &&
    (parsed.hostname === 'github.com' ||
      parsed.hostname === 'objects.githubusercontent.com' ||
      parsed.hostname === 'release-assets.githubusercontent.com');

  if (!allowedHost) {
    res.status(400).json({ error: 'Разрешены только официальные URL релизов GitHub.' });
    return;
  }

  try {
    const ghRes = await fetch(parsed.toString(), {
      headers: { 'User-Agent': 'OmniOffice-AutoUpdater/2.0.0' },
      signal: AbortSignal.timeout(10000),
    });
    if (!ghRes.ok) {
      res.status(ghRes.status).json({ error: `Не удалось получить SHA256SUMS.txt (${ghRes.status}).` });
      return;
    }
    const text = await ghRes.text();
    res.type('text/plain').send(text.slice(0, 100_000));
  } catch (err) {
    res.status(502).json({
      error: err instanceof Error ? err.message : 'Ошибка загрузки SHA256SUMS.txt.',
    });
  }
});

app.get('/api/github-workflows', (_req, res) => {
  const workflowFiles = [
    '.github/workflows/build-windows-android.yml',
    '.github/workflows/release-windows-android.yml',
  ];
  const files = workflowFiles
    .map((relPath) => {
      const fullPath = path.join(__dirname, relPath);
      if (!fs.existsSync(fullPath)) return null;
      return {
        path: relPath,
        name: path.basename(relPath),
        content: fs.readFileSync(fullPath, 'utf8'),
      };
    })
    .filter((item): item is { path: string; name: string; content: string } => Boolean(item));

  res.json({ files });
});

app.get('/api/download-source-zip', async (_req, res) => {
  try {
    const zip = new JSZip();
    const rootDir = __dirname;
    for (const fileName of SAFE_ROOT_FILES) {
      const fullPath = path.join(rootDir, fileName);
      if (fs.existsSync(fullPath) && fs.statSync(fullPath).isFile()) {
        zip.file(fileName, fs.readFileSync(fullPath));
      }
    }
    for (const dirName of SAFE_SOURCE_DIRS) {
      addDirectoryToZip(zip, rootDir, dirName);
    }

    const buffer = await zip.generateAsync({
      type: 'nodebuffer',
      compression: 'DEFLATE',
      compressionOptions: { level: 6 },
    });

    res.setHeader('Content-Type', 'application/zip');
    res.setHeader('Content-Disposition', 'attachment; filename="OmniOffice_Rust_Win_Android.zip"');
    res.setHeader('Content-Length', String(buffer.length));
    res.send(buffer);
  } catch (err) {
    res.status(500).json({
      error: err instanceof Error ? err.message : 'Не удалось собрать архив исходного кода.',
    });
  }
});

const ALLOWED_FREE_GEMINI_MODELS = new Set(['gemini-helium', 'gemini-3.5-flash-lite']);

app.get('/api/ai/status', (_req, res) => {
  res.json({
    geminiReady: Boolean(process.env.GEMINI_API_KEY),
    defaultModel: 'gemini-helium',
    availableFreeModels: ['gemini-helium', 'gemini-3.5-flash-lite'],
    priorityProvider: 'gemini-free',
  });
});

app.post('/api/ai/office-assist', async (req, res) => {
  try {
    const {
      mode = 'word',
      action = 'chat',
      prompt = '',
      documentContext = '',
      model = 'gemini-helium',
      history = [],
      useWebSearch = false,
    } = req.body as {
      mode?: 'word' | 'excel' | 'powerpoint';
      action?: string;
      prompt?: string;
      documentContext?: string;
      model?: string;
      history?: Array<{ role: 'user' | 'assistant'; text: string }>;
      useWebSearch?: boolean;
    };

    if (!prompt || typeof prompt !== 'string' || !prompt.trim()) {
      res.status(400).json({ error: 'Введите запрос для ИИ-ассистента OmniOffice.' });
      return;
    }

    const ai = getAiClient();
    const safeModel = ALLOWED_FREE_GEMINI_MODELS.has(model) ? model : 'gemini-helium';
    const trimmedContext = typeof documentContext === 'string' ? documentContext.slice(0, 14000) : '';

    const systemInstructionMap: Record<string, string> = {
      word: 'Ты встроенный ИИ-ассистент OmniWord (аналог Microsoft 365 Copilot). Отвечай на русском языке (если пользователь не попросил перевод). Если просят отредактировать, продолжить, резюмировать или создать раздел/таблицу — выдавай чистый, готовый к вставке текст или простой HTML (h2, p, ul/li, table) без markdown-ограждений ```. Если просят диаграмму Mermaid SmartArt — верни блок ```mermaid ... ```.',
      excel:
        'Ты встроенный ИИ-аналитик OmniExcel (поддерживает 459 формул Excel на базе HyperFormula + Excel 365 EN/RU: SUM/СУММ, SUMIFS, XLOOKUP/ПРОСМОТРX, XMATCH, LET/ПУСТЬ, SEQUENCE, TAKE, DROP, VSTACK, UNIQUE/УНИК, SORT/СОРТ, FILTER/ФИЛЬТР, VLOOKUP/ВПР, INDEX, MATCH, PMT/ПЛТ, XNPV, XIRR, SLOPE, RSQ, FORECAST, CORREL, T.DIST, BINOM.DIST, POISSON.DIST, DATEDIF, YEARFRAC, EFFECT, ERF, BITAND, ROMAN, CONVERT, TEXTSPLIT, WORKDAY и др.). Если пользователь просит формулу — верни на первой строке точную формулу, начинающуюся с "=", а ниже краткое пояснение на русском. Если просят создать таблицу — верни чистую Markdown-таблицу с разделителем "|".',
      powerpoint:
        'Ты встроенный ИИ-дизайнер презентаций OmniSlides. Если просят создать презентацию из нескольких слайдов в JSON — верни валидный JSON-массив объектов {"title","subtitle","body","layout","notes"} (layout: "title" | "bullets" | "metrics" | "table" | "timeline" | "chart"). Для макета "table" пиши строки таблицы через "|". Если просят диаграмму SmartArt Mermaid — верни блок ```mermaid ... ```. Если просят создать один слайд — верни 4 блока с метками:\nЗАГОЛОВОК: ...\nПОДЗАГОЛОВОК: ...\nТЕЗИСЫ:\n• ...\n• ...\n• ...\nЗАМЕТКИ: ...',
    };

    const historyText = Array.isArray(history)
      ? history
          .slice(-6)
          .map((h) => `${h.role === 'user' ? 'Пользователь' : 'Ассистент'}: ${String(h.text || '').slice(0, 1200)}`)
          .join('\n')
      : '';

    const fullPrompt = [
      `Активный модуль: ${mode.toUpperCase()} | Режим: ${action}`,
      trimmedContext ? `Текущее содержимое документа:\n${trimmedContext}` : '',
      historyText ? `История диалога:\n${historyText}` : '',
      `Запрос пользователя:\n${prompt.trim().slice(0, 4000)}`,
    ]
      .filter(Boolean)
      .join('\n\n---\n\n');

    const interaction = await ai.interactions.create({
      model: safeModel,
      input: fullPrompt,
      system_instruction: systemInstructionMap[mode] || systemInstructionMap.word,
      ...(useWebSearch ? { tools: [{ type: 'google_search' as const }] } : {}),
      generation_config: {
        thinking_level: safeModel === 'gemini-helium' ? 'low' : 'minimal',
      },
      store: false,
    });

    const answer = interaction.output_text?.trim();
    if (!answer) {
      res.status(502).json({ error: 'Модель Gemini вернула пустой ответ.' });
      return;
    }

    const sources = useWebSearch ? extractCitationSources(interaction.steps) : [];

    res.json({
      answer,
      provider: 'gemini-free',
      model: safeModel,
      sources,
    });
  } catch (err) {
    const formatted = formatGeminiError(err);
    res.status(formatted.status).json({ error: formatted.message });
  }
});

app.post('/api/ai/office-assist-stream', async (req, res) => {
  try {
    const {
      mode = 'word',
      action = 'chat',
      prompt = '',
      documentContext = '',
      model = 'gemini-helium',
      history = [],
      useWebSearch = false,
    } = req.body as {
      mode?: 'word' | 'excel' | 'powerpoint';
      action?: string;
      prompt?: string;
      documentContext?: string;
      model?: string;
      history?: Array<{ role: 'user' | 'assistant'; text: string }>;
      useWebSearch?: boolean;
    };

    if (!prompt || typeof prompt !== 'string' || !prompt.trim()) {
      res.status(400).json({ error: 'Введите запрос для ИИ-ассистента OmniOffice.' });
      return;
    }

    const ai = getAiClient();
    const safeModel = ALLOWED_FREE_GEMINI_MODELS.has(model) ? model : 'gemini-helium';
    const trimmedContext = typeof documentContext === 'string' ? documentContext.slice(0, 14000) : '';

    const systemInstructionMap: Record<string, string> = {
      word: 'Ты встроенный ИИ-ассистент OmniWord (аналог Microsoft 365 Copilot). Отвечай на русском языке (если пользователь не попросил перевод). Если просят отредактировать, продолжить, резюмировать или создать раздел/таблицу — выдавай чистый, готовый к вставке текст или простой HTML (h2, p, ul/li, table) без markdown-ограждений ```. Если просят диаграмму Mermaid SmartArt — верни блок ```mermaid ... ```.',
      excel:
        'Ты встроенный ИИ-аналитик OmniExcel (459 формул HyperFormula + Excel 365 EN/RU). Если просят формулу — верни на первой строке точную формулу, начинающуюся с "=", а ниже краткое пояснение. Если просят таблицу — верни чистую Markdown-таблицу с разделителем "|".',
      powerpoint:
        'Ты встроенный ИИ-дизайнер презентаций OmniSlides. Если просят презентацию в JSON — верни валидный JSON-массив [{"title","subtitle","body","layout","notes"}] (layout: "title" | "bullets" | "metrics" | "table" | "timeline" | "chart"). Для SmartArt верни блок ```mermaid ... ```. Для одного слайда: ЗАГОЛОВОК / ПОДЗАГОЛОВОК / ТЕЗИСЫ / ЗАМЕТКИ.',
    };

    const historyText = Array.isArray(history)
      ? history
          .slice(-6)
          .map((h) => `${h.role === 'user' ? 'Пользователь' : 'Ассистент'}: ${String(h.text || '').slice(0, 1200)}`)
          .join('\n')
      : '';

    const fullPrompt = [
      `Активный модуль: ${mode.toUpperCase()} | Режим: ${action}`,
      trimmedContext ? `Текущее содержимое документа:\n${trimmedContext}` : '',
      historyText ? `История диалога:\n${historyText}` : '',
      `Запрос пользователя:\n${prompt.trim().slice(0, 4000)}`,
    ]
      .filter(Boolean)
      .join('\n\n---\n\n');

    res.setHeader('Content-Type', 'text/event-stream; charset=utf-8');
    res.setHeader('Cache-Control', 'no-cache, no-transform');
    res.setHeader('Connection', 'keep-alive');
    res.flushHeaders?.();

    const stream = await ai.interactions.create({
      model: safeModel,
      input: fullPrompt,
      system_instruction: systemInstructionMap[mode] || systemInstructionMap.word,
      ...(useWebSearch ? { tools: [{ type: 'google_search' as const }] } : {}),
      generation_config: {
        thinking_level: safeModel === 'gemini-helium' ? 'low' : 'minimal',
      },
      stream: true,
      store: false,
    });

    let fullText = '';
    let finalSteps: unknown = undefined;

    for await (const event of stream) {
      if (event.event_type === 'step.delta' && event.delta?.type === 'text' && event.delta.text) {
        fullText += event.delta.text;
        res.write(`data: ${JSON.stringify({ type: 'delta', text: event.delta.text })}\n\n`);
      } else if (event.event_type === 'interaction.completed') {
        finalSteps = (event as { interaction?: { steps?: unknown } }).interaction?.steps;
      }
    }

    const sources = useWebSearch ? extractCitationSources(finalSteps) : [];
    res.write(
      `data: ${JSON.stringify({
        type: 'done',
        answer: fullText.trim(),
        model: safeModel,
        sources,
      })}\n\n`
    );
    res.end();
  } catch (err) {
    const formatted = formatGeminiError(err);
    if (!res.headersSent) {
      res.status(formatted.status).json({ error: formatted.message });
    } else {
      res.write(`data: ${JSON.stringify({ type: 'error', error: formatted.message })}\n\n`);
      res.end();
    }
  }
});

app.post('/api/ai/vision-ocr', async (req, res) => {
  try {
    const {
      imageBase64 = '',
      mimeType = 'image/png',
      targetMode = 'word',
      instruction = '',
    } = req.body as {
      imageBase64?: string;
      mimeType?: string;
      targetMode?: 'word' | 'excel' | 'powerpoint';
      instruction?: string;
    };

    const cleanBase64 = imageBase64.replace(/^data:[^;]+;base64,/, '').trim();
    if (!cleanBase64) {
      res.status(400).json({ error: 'Загрузите изображение, скан или фото таблицы для распознавания.' });
      return;
    }

    const safeMime = /^image\/(png|jpeg|jpg|webp|gif)$/i.test(mimeType)
      ? mimeType === 'image/jpg'
        ? 'image/jpeg'
        : mimeType
      : 'image/png';

    const promptByMode =
      targetMode === 'excel'
        ? 'Распознай таблицу, чек или цифры с изображения максимально точно. Верни чистую Markdown-таблицу с разделителем "|" (первая строка — заголовки столбцов, числа без лишних текстовых суффиксов, чтобы их можно было сразу импортировать в Excel).'
        : targetMode === 'powerpoint'
          ? 'Преобразуй содержание изображения в готовый слайд презентации в формате:\nЗАГОЛОВОК: ...\nПОДЗАГОЛОВОК: ...\nТЕЗИСЫ:\n• ...\n• ...\n• ...\nЗАМЕТКИ: ...'
          : 'Выполни точное OCR-распознавание документа/фото и оформи результат в виде чистого структурированного HTML (h2, p, ul, table) без markdown-ограждений ```.';

    const ai = getAiClient();
    const interaction = await ai.interactions.create({
      model: 'gemini-helium',
      input: [
        {
          type: 'image',
          mime_type: safeMime,
          data: cleanBase64,
        },
        {
          type: 'text',
          text: instruction.trim()
            ? `${promptByMode}\n\nДополнительная просьба пользователя: ${instruction.trim().slice(0, 600)}`
            : promptByMode,
        },
      ],
      generation_config: { thinking_level: 'low' },
      store: false,
    });

    const answer = interaction.output_text?.trim();
    if (!answer) {
      res.status(502).json({ error: 'Не удалось распознать текст с изображения.' });
      return;
    }

    res.json({
      answer,
      model: 'gemini-helium',
      provider: 'gemini-free',
    });
  } catch (err) {
    const formatted = formatGeminiError(err);
    res.status(formatted.status).json({ error: formatted.message });
  }
});

const documentCommandSchema = z.object({
  mode: z.enum(['word', 'excel', 'powerpoint']).default('word'),
  instruction: z.string().trim().min(1, 'Введите указание для редактирования документа.').max(4000),
  documentContext: z.string().max(18000).optional().default(''),
  crossSuiteContext: z
    .object({
      word: z.string().max(12000).optional(),
      excel: z.string().max(12000).optional(),
      slides: z.string().max(12000).optional(),
    })
    .optional(),
  model: z.string().optional().default('gemini-helium'),
  history: z
    .array(
      z.object({
        role: z.enum(['user', 'assistant']),
        text: z.string().max(1500),
      })
    )
    .max(8)
    .optional()
    .default([]),
});

app.post('/api/ai/document-command', async (req, res) => {
  try {
    const parsed = documentCommandSchema.safeParse(req.body);
    if (!parsed.success) {
      res.status(400).json({
        error: parsed.error.issues[0]?.message || 'Некорректные параметры команды документа.',
      });
      return;
    }

    const { mode, instruction, documentContext, crossSuiteContext, model, history } = parsed.data;
    const ai = getAiClient();
    const safeModel = ALLOWED_FREE_GEMINI_MODELS.has(model) ? model : 'gemini-helium';

    const historyText = history
      .slice(-6)
      .map((h) => `${h.role === 'user' ? 'Пользователь' : 'Ассистент'}: ${h.text.slice(0, 900)}`)
      .join('\n');

    const crossDigest = crossSuiteContext
      ? [
          crossSuiteContext.word ? `[Word]:\n${crossSuiteContext.word.slice(0, 5000)}` : '',
          crossSuiteContext.excel ? `[Excel]:\n${crossSuiteContext.excel.slice(0, 5000)}` : '',
          crossSuiteContext.slides ? `[PowerPoint]:\n${crossSuiteContext.slides.slice(0, 5000)}` : '',
        ]
          .filter(Boolean)
          .join('\n\n')
      : '';

    const fullPrompt = [
      `Активный редактор: ${mode.toUpperCase()}`,
      documentContext ? `Текущее состояние активного документа:\n${documentContext.slice(0, 14000)}` : '',
      crossDigest ? `Контекст соседних модулей OmniOffice:\n${crossDigest}` : '',
      historyText ? `История диалога:\n${historyText}` : '',
      `Указание пользователя:\n${instruction}`,
    ]
      .filter(Boolean)
      .join('\n\n---\n\n');

    const interaction = await ai.interactions.create({
      model: safeModel,
      input: fullPrompt,
      system_instruction: `Ты исполнительный ИИ-агент пакета OmniOffice (Word, Excel, PowerPoint). Твоя задача — выполнять прямые указания пользователя по изменению документов и возвращать JSON формата {"reply": string, "operations": [...]}.
Поддерживаемые операции в массиве operations:
1) {"type":"word_replace_text","find":"старый текст","replace":"новый текст","replaceAll":true} — точечная замена фразы/термина в Word без переписывания всего документа.
2) {"type":"word_apply_redlines","edits":[{"before":"фраза до","after":"фраза после","reason":"почему"}]} — список точечных правок (Track Changes) в Word.
3) {"type":"word_append_html","html":"<h2>...</h2><p>...</p>"} — добавить новый раздел/таблицу/резюме в конец документа Word (чистый HTML h1-h3,p,ul,ol,table без тегов script).
4) {"type":"word_replace_html","title":"опц. заголовок","html":"<h1>...</h1>..."} — полная переработка/перевод/редактура документа Word целиком.
5) {"type":"word_set_header_footer","headerText":"...","footerText":"...","watermarkText":"..."} — задать колонтитулы или водяной знак Word.
6) {"type":"excel_set_cells","updates":{"A1":"Значение","D7":"=SUM(D2:D6)"},"sheetName":"опц. имя листа"} — записать значения и формулы HyperFormula в конкретные ячейки Excel.
7) {"type":"excel_rename_sheet","name":"Новое имя"} — переименовать текущий лист Excel.
8) {"type":"excel_add_sheet","name":"Название листа","rows":[["Кол1","Кол2"],["Знач1","=A2*2"]]} — создать новый лист Excel с готовыми данными и формулами.
9) {"type":"excel_sort_active","colIndex":0,"direction":"asc"} — отсортировать активный лист Excel по индексу столбца (0 = A).
10) {"type":"slides_update_active","title":"...","subtitle":"...","body":"...","notes":"...","layout":"title|bullets|two-col|metrics|table|timeline|chart"} — изменить текущий слайд PowerPoint.
11) {"type":"slides_add_slide","title":"...","subtitle":"...","body":"...","layout":"bullets|metrics|table|timeline|chart|two-col","notes":"..."} — добавить новый слайд.
12) {"type":"slides_replace_deck","title":"...","slides":[{"title":"...","subtitle":"...","body":"...","layout":"...","notes":"..."}]} — пересобрать всю презентацию PowerPoint целиком.
13) {"type":"slides_set_theme","themeId":"executive|midnight|emerald|crimson|paper|blueprint"} — сменить тему оформления презентации.
14) {"type":"switch_module","mode":"word|excel|powerpoint"} — переключиться в другой редактор, если нужно.

Правила:
- Если пользователь просит внести правки, всегда формируй минимально достаточный и точный список operations.
- Если пользователь задаёт просто аналитический вопрос (например, сверка фактов или объяснение без изменения файла), оставь operations: [] и подробно ответь в reply.
- В поле reply пиши краткий и понятный отчёт на русском языке.`,
      generation_config: {
        thinking_level: safeModel === 'gemini-helium' ? 'low' : 'minimal',
      },
      response_format: {
        type: 'text',
        mime_type: 'application/json',
        schema: {
          type: 'object',
          properties: {
            reply: { type: 'string' },
            operations: {
              type: 'array',
              items: {
                type: 'object',
                properties: {
                  type: { type: 'string' },
                },
                required: ['type'],
              },
            },
          },
          required: ['reply', 'operations'],
        },
      },
      store: false,
    });

    const rawText = interaction.output_text?.trim();
    if (!rawText) {
      res.status(502).json({ error: 'Gemini вернул пустой ответ команды.' });
      return;
    }

    let parsedJson: unknown = rawText;
    try {
      parsedJson = JSON.parse(rawText);
    } catch {
      const m = /\{[\s\S]*\}/.exec(rawText);
      if (m) {
        try {
          parsedJson = JSON.parse(m[0]);
        } catch {
          parsedJson = { reply: rawText, operations: [] };
        }
      }
    }

    const record =
      parsedJson && typeof parsedJson === 'object'
        ? (parsedJson as { reply?: unknown; operations?: unknown })
        : { reply: rawText, operations: [] };

    res.json({
      reply: typeof record.reply === 'string' && record.reply.trim() ? record.reply.trim() : 'Команда обработана.',
      operations: Array.isArray(record.operations) ? record.operations : [],
      provider: 'gemini-free',
      model: safeModel,
    });
  } catch (err) {
    const formatted = formatGeminiError(err);
    res.status(formatted.status).json({ error: formatted.message });
  }
});

const ALLOWED_TTS_VOICES = new Set(['Kore', 'Puck', 'Charon', 'Fenrir', 'Zephyr']);

app.post('/api/ai/tts', async (req, res) => {
  try {
    const {
      text = '',
      voice = 'Kore',
      style = 'Чёткий, выразительный деловой диктор на русском языке',
    } = req.body as {
      text?: string;
      voice?: string;
      style?: string;
    };

    const cleanText = text.replace(/\s+/g, ' ').trim().slice(0, 2400);
    if (!cleanText) {
      res.status(400).json({ error: 'Нет текста для озвучивания.' });
      return;
    }

    const safeVoice = ALLOWED_TTS_VOICES.has(voice) ? voice : 'Kore';
    const audioAi = getAudioAiClient();

    const interaction = await audioAi.interactions.create({
      model: 'gemini-3.8-flash-lite-tts',
      input: [
        {
          type: 'text',
          text: cleanText,
          annotations: [
            {
              type: 'speech_metadata',
              style: style.slice(0, 160),
            },
          ],
        },
      ],
      response_format: { type: 'audio' },
      generation_config: {
        speech_config: [
          {
            language: 'ru-RU',
            voice: safeVoice,
          },
        ],
      },
      store: false,
    });

    const audio = interaction.output_audio;
    if (!audio?.data) {
      res.status(502).json({ error: 'Модель Gemini TTS не вернула аудиопоток.' });
      return;
    }

    res.json({
      audioBase64: audio.data,
      mimeType: audio.mime_type || 'audio/wav',
      voice: safeVoice,
      model: 'gemini-3.8-flash-lite-tts',
    });
  } catch (err) {
    const formatted = formatGeminiError(err);
    res.status(formatted.status).json({ error: formatted.message });
  }
});

app.post('/api/ai/transcribe', async (req, res) => {
  try {
    const {
      audioBase64 = '',
      mimeType = 'audio/webm',
      instruction = 'Точно расшифруй речь на русском языке с расстановкой знаков препинания. Верни только чистый текст расшифровки.',
    } = req.body as {
      audioBase64?: string;
      mimeType?: string;
      instruction?: string;
    };

    const cleanBase64 = audioBase64.replace(/^data:[^;]+;base64,/, '').trim();
    if (!cleanBase64) {
      res.status(400).json({ error: 'Передайте аудиозапись для расшифровки.' });
      return;
    }

    const safeMime = /^audio\/(webm|wav|mp3|mpeg|ogg|mp4|m4a)/i.test(mimeType)
      ? mimeType.split(';')[0]
      : 'audio/webm';

    const audioAi = getAudioAiClient();
    const interaction = await audioAi.interactions.create({
      model: 'gemini-3.5-transcribe',
      input: [
        {
          type: 'audio',
          data: cleanBase64,
          mime_type: safeMime,
        },
        {
          type: 'text',
          text: instruction.slice(0, 500),
        },
      ],
      store: false,
    });

    const transcript = interaction.output_text?.trim();
    if (!transcript) {
      res.status(502).json({ error: 'Не удалось распознать речь из аудио.' });
      return;
    }

    res.json({
      transcript,
      model: 'gemini-3.5-transcribe',
    });
  } catch (err) {
    const formatted = formatGeminiError(err);
    res.status(formatted.status).json({ error: formatted.message });
  }
});

app.post('/api/analyze-omnicore', async (req, res) => {
  try {
    const {
      files,
      selectedDonors = [],
      architecturePreset = 'web-frankenstein',
      customNotes = '',
    } = req.body as {
      files?: Array<{ name: string; mimeType: string; content: string; modifiedTime?: string }>;
      selectedDonors?: Array<{ name: string; repo: string; role: string }>;
      architecturePreset?: string;
      customNotes?: string;
    };

    if (!Array.isArray(files) || files.length === 0) {
      res.status(400).json({
        error: 'Передайте хотя бы один файл из Google Диска для анализа проекта Омникор.',
      });
      return;
    }

    const ai = getAiClient();

    const filesDigest = files
      .slice(0, 8)
      .map((f, idx) => {
        const safeContent = (f.content || '').slice(0, 18000);
        return `### Файл ${idx + 1}: ${f.name} (${f.mimeType})\n${safeContent}`;
      })
      .join('\n\n---\n\n');

    const donorsText =
      selectedDonors.length > 0
        ? selectedDonors.map((d) => `- ${d.name} (${d.repo}): ${d.role}`).join('\n')
        : 'Не ограничено — предложи оптимальную связку нескольких open-source доноров.';

    const prompt = `Проанализируй файлы проекта «Омникор» пользователя с Google Диска и подготовь практический архитектурный разбор интеграции гибридного офисного пакета («Франкенштейн» из нескольких open-source репозиториев с GitHub, лицензия не важна — приложение для личного пользования, копирование и переработка модулей разрешены) с единым интерфейсом в стиле MS Office (Fluent Ribbon, вкладки без перескакивания между окнами), управлением файлами из Google Диска, одновременным редактированием (CRDT) и сохранением истории версий.

Выбранный пресет пользователя: ${architecturePreset}
Выбранные доноры:
${donorsText}

Дополнительные пожелания пользователя:
${customNotes || 'Собрать лучшего Франкенштейна из нескольких доноров, добавить полезные фичи поверх MS Office, сохранить привычное расположение вкладок MS Office.'}

Содержимое файлов Омникора с Google Диска:
${filesDigest}

Верни строго структурированный JSON на русском языке. Будь максимально конкретным: ссылайся на реальные сущности, модули, стек и требования, найденные в файлах Омникора.`;

    const interaction = await ai.interactions.create({
      model: 'gemini-helium',
      input: prompt,
      system_instruction:
        'Ты главный системный архитектор по интеграции open-source офисных движков (Univer, ONLYOFFICE, Collabora, Canvas-Editor, SuperDoc, PPTist, Yjs/Hocuspocus, Fluent UI). Отвечай строго на русском языке, технически точно, без воды и маркетинговых клише.',
      store: false,
      response_format: {
        type: 'text',
        mime_type: 'application/json',
        schema: {
          type: 'object',
          properties: {
            summary: {
              type: 'string',
              description: 'Краткое резюме того, как устроен Омникор по прочитанным файлам и как лучше встроить офис.',
            },
            detectedStack: {
              type: 'array',
              items: { type: 'string' },
              description: 'Обнаруженные в файлах Омникора технологии, модули, хранилища и архитектурные решения.',
            },
            recommendedPreset: {
              type: 'string',
              enum: ['web-frankenstein', 'ooxml-heavy', 'local-hybrid'],
              description: 'Рекомендуемый архитектурный вариант Франкенштейна.',
            },
            presetRationale: {
              type: 'string',
              description: 'Почему именно этот вариант лучше подходит под текущий Омникор.',
            },
            integrationPoints: {
              type: 'array',
              items: {
                type: 'object',
                properties: {
                  area: { type: 'string' },
                  approach: { type: 'string' },
                  donorSource: { type: 'string' },
                },
                required: ['area', 'approach', 'donorSource'],
              },
            },
            risks: {
              type: 'array',
              items: {
                type: 'object',
                properties: {
                  risk: { type: 'string' },
                  mitigation: { type: 'string' },
                },
                required: ['risk', 'mitigation'],
              },
            },
            customFeaturesForOmniCore: {
              type: 'array',
              items: { type: 'string' },
              description: 'Конкретные дополнительные фичи поверх MS Office, полезные именно для этого Омникора.',
            },
            tailoredSectionAddendum: {
              type: 'string',
              description: 'Готовый подробный раздел для вставки в ТЗ в формате Markdown с привязкой к конкретным модулям Омникора из файлов.',
            },
          },
          required: [
            'summary',
            'detectedStack',
            'recommendedPreset',
            'presetRationale',
            'integrationPoints',
            'risks',
            'customFeaturesForOmniCore',
            'tailoredSectionAddendum',
          ],
        },
      },
    });

    const jsonText = interaction.output_text?.trim();
    if (!jsonText) {
      res.status(502).json({ error: 'Модель вернула пустой ответ при анализе файлов Омникора.' });
      return;
    }

    const parsed = JSON.parse(jsonText);
    res.json(parsed);
  } catch (err) {
    const formatted = formatGeminiError(err);
    res.status(formatted.status).json({ error: formatted.message });
  }
});

app.post('/api/search-donors', async (req, res) => {
  try {
    const { query, module = 'all', omnicoreContext = '' } = req.body as {
      query?: string;
      module?: string;
      omnicoreContext?: string;
    };

    if (!query || !query.trim()) {
      res.status(400).json({ error: 'Введите запрос для поиска open-source доноров на GitHub.' });
      return;
    }

    const ai = getAiClient();
    const prompt = `Найди реальные open-source репозитории на GitHub, которые подойдут как доноры кода для личного гибридного офисного пакета («Франкенштейна» в стиле MS Office, лицензия не важна — можно забирать отдельные движки, парсеры, UI-компоненты и модули).
Область/модуль: ${module}
Запрос пользователя: ${query.trim()}
${omnicoreContext ? `Контекст Омникора: ${omnicoreContext.slice(0, 2000)}` : ''}

Для каждого найденного репозитория укажи:
1. Название и путь на GitHub (owner/repo)
2. Какую конкретно подсистему/модуль стоит вырезать и забрать в «Франкенштейна»
3. Стек, формат файлов (OOXML/Canvas/DOM/CRDT) и плюсы/подводные камни при стыковке с другими донорами.`;

    const interaction = await ai.interactions.create({
      model: 'gemini-helium',
      input: prompt,
      system_instruction:
        'Ты архитектор open-source систем. Используй поиск Google для проверки актуальных GitHub-репозиториев. Отвечай структурированно на русском языке в Markdown.',
      tools: [{ type: 'google_search' }],
      store: false,
    });

    const sources: Array<{ url: string; title?: string }> = [];
    const seen = new Set<string>();
    for (const step of interaction.steps ?? []) {
      if (step.type === 'model_output') {
        for (const block of step.content ?? []) {
          if (block.type === 'text') {
            for (const ann of block.annotations ?? []) {
              if (ann.type === 'url_citation' && ann.url && !seen.has(ann.url)) {
                seen.add(ann.url);
                sources.push({ url: ann.url, title: ann.title });
              }
            }
          }
        }
      }
    }

    res.json({
      answer: interaction.output_text?.trim() || 'Не удалось получить результаты поиска доноров.',
      sources,
    });
  } catch (err) {
    const formatted = formatGeminiError(err);
    res.status(formatted.status).json({ error: formatted.message });
  }
});

app.post('/api/refine-tz-section', async (req, res) => {
  try {
    const {
      sectionTitle,
      currentContent,
      instruction,
      omnicoreSummary = '',
      selectedDonors = [],
    } = req.body as {
      sectionTitle?: string;
      currentContent?: string;
      instruction?: string;
      omnicoreSummary?: string;
      selectedDonors?: string[];
    };

    if (!sectionTitle || !instruction?.trim()) {
      res.status(400).json({ error: 'Укажите раздел и инструкцию для доработки ТЗ.' });
      return;
    }

    const ai = getAiClient();
    const prompt = `Доработай раздел технического задания (ТЗ) на интеграцию гибридного MS Office («Франкенштейн» из нескольких open-source доноров, личное приложение, лицензия не важна) в проект Омникор.

Раздел: ${sectionTitle}
Активные доноры: ${selectedDonors.join(', ') || 'стандартный набор'}
${omnicoreSummary ? `Контекст Омникора: ${omnicoreSummary}` : ''}

Текущий текст раздела:
${currentContent || ''}

Задача по доработке:
${instruction.trim()}

Верни только обновлённый текст этого раздела на русском языке в чистом структурированном виде (подзаголовки, списки требований, конкретные технические параметры, без вводных фраз вроде «Вот обновлённый текст»).`;

    const interaction = await ai.interactions.create({
      model: 'gemini-helium',
      input: prompt,
      system_instruction:
        'Ты системный аналитик и технический писатель. Пиши чёткие, проверяемые инженерные требования для ТЗ на русском языке.',
      store: false,
    });

    const updatedContent = interaction.output_text?.trim();
    if (!updatedContent) {
      res.status(502).json({ error: 'Модель не вернула обновлённый текст раздела.' });
      return;
    }

    res.json({ content: updatedContent });
  } catch (err) {
    const formatted = formatGeminiError(err);
    res.status(formatted.status).json({ error: formatted.message });
  }
});

const AgentRequestSchema = z.object({
  goal: z.string().trim().min(3, 'Опишите цель для ИИ-агента.').max(2000),
  contextWord: z.string().max(6000).optional().default(''),
  contextExcel: z.string().max(6000).optional().default(''),
  contextSlides: z.string().max(6000).optional().default(''),
});

app.post('/api/ai/agent', async (req, res) => {
  const parsed = AgentRequestSchema.safeParse(req.body);
  if (!parsed.success) {
    res.status(400).json({
      error: parsed.error.issues[0]?.message || 'Некорректные параметры запроса к ИИ-агенту.',
    });
    return;
  }

  try {
    const ai = getAiClient();
    const { goal, contextWord, contextExcel, contextSlides } = parsed.data;
    const inputPrompt = [
      `Цель пользователя: ${goal}`,
      contextWord ? `Контекст Word:\n${contextWord}` : '',
      contextExcel ? `Контекст Excel:\n${contextExcel}` : '',
      contextSlides ? `Контекст Slides:\n${contextSlides}` : '',
      'Составь практический пошаговый план из 2–4 действий, охватывающий нужные модули (word, excel, powerpoint).',
    ]
      .filter(Boolean)
      .join('\n\n---\n\n');

    const interaction = await ai.interactions.create({
      model: 'gemini-helium',
      input: inputPrompt,
      system_instruction:
        'Ты кросс-офисный агент OmniOffice v2.0. Возвращай строго JSON по схеме: summary (краткое резюме плана на русском) и actions (2–4 шага). Для insert_word_html в payload давай чистый HTML (h2/p/ul/table без markdown). Для insert_excel_formula в payload давай одну рабочую формулу Excel начинающуюся с "=". Для append_slide в payload давай 3–5 кратких тезисов по одному на строку.',
      generation_config: { thinking_level: 'low' },
      store: false,
      response_format: {
        type: 'text',
        mime_type: 'application/json',
        schema: {
          type: 'object',
          properties: {
            summary: { type: 'string' },
            actions: {
              type: 'array',
              items: {
                type: 'object',
                properties: {
                  id: { type: 'string' },
                  module: { type: 'string', enum: ['word', 'excel', 'powerpoint'] },
                  label: { type: 'string' },
                  rationale: { type: 'string' },
                  actionType: {
                    type: 'string',
                    enum: ['insert_word_html', 'insert_excel_formula', 'append_slide'],
                  },
                  payload: { type: 'string' },
                },
                required: ['id', 'module', 'label', 'rationale', 'actionType', 'payload'],
              },
            },
          },
          required: ['summary', 'actions'],
        },
      },
    });

    const jsonText = interaction.output_text?.trim();
    if (!jsonText) {
      res.status(502).json({ error: 'ИИ-агент вернул пустой план.' });
      return;
    }

    const plan = JSON.parse(jsonText) as {
      summary: string;
      actions: Array<{
        id: string;
        module: 'word' | 'excel' | 'powerpoint';
        label: string;
        rationale: string;
        actionType: 'insert_word_html' | 'insert_excel_formula' | 'append_slide';
        payload: string;
      }>;
    };

    res.json({
      summary: plan.summary,
      model: 'gemini-helium',
      actions: Array.isArray(plan.actions) ? plan.actions.slice(0, 6) : [],
    });
  } catch (err) {
    const formatted = formatGeminiError(err);
    res.status(formatted.status).json({ error: formatted.message });
  }
});

function computeCosineSimilarity(a: number[], b: number[]): number {
  const len = Math.min(a.length, b.length);
  if (len === 0) return 0;
  let dot = 0;
  let normA = 0;
  let normB = 0;
  for (let i = 0; i < len; i++) {
    const va = a[i] || 0;
    const vb = b[i] || 0;
    dot += va * vb;
    normA += va * va;
    normB += vb * vb;
  }
  const denom = Math.sqrt(normA) * Math.sqrt(normB);
  return denom > 0 ? dot / denom : 0;
}

const SemanticSearchRequestSchema = z.object({
  query: z.string().trim().min(3, 'Введите смысловой запрос не короче 3 символов.').max(600),
  chunks: z
    .array(
      z.object({
        id: z.string().min(1).max(120),
        module: z.enum(['word', 'excel', 'powerpoint', 'vault']),
        title: z.string().min(1).max(200),
        text: z.string().min(1).max(4000),
      })
    )
    .min(1, 'В открытых документах пока нет текста для семантического поиска.')
    .max(24),
});

app.post('/api/ai/semantic-search', async (req, res) => {
  const parsed = SemanticSearchRequestSchema.safeParse(req.body);
  if (!parsed.success) {
    res.status(400).json({
      error: parsed.error.issues[0]?.message || 'Некорректные параметры семантического поиска.',
    });
    return;
  }

  try {
    const ai = getAiClient();
    const { query, chunks } = parsed.data;
    const result = await ai.models.embedContent({
      model: 'gemini-embedding-2',
      contents: [query, ...chunks.map((c) => `${c.title}\n${c.text.slice(0, 1400)}`)],
    });

    const embeddings = result.embeddings ?? [];
    const queryVector = embeddings[0]?.values ?? [];
    if (!queryVector.length) {
      res.status(502).json({ error: 'Gemini Embedding-2 не вернул вектор запроса.' });
      return;
    }

    const matches = chunks
      .map((chunk, idx) => {
        const vec = embeddings[idx + 1]?.values ?? [];
        return {
          id: chunk.id,
          module: chunk.module,
          title: chunk.title,
          snippet: chunk.text.replace(/\s+/g, ' ').trim().slice(0, 140),
          score: computeCosineSimilarity(queryVector, vec),
        };
      })
      .sort((a, b) => b.score - a.score)
      .slice(0, 6);

    res.json({
      matches,
      model: 'gemini-embedding-2',
    });
  } catch (err) {
    const formatted = formatGeminiError(err);
    res.status(formatted.status).json({ error: formatted.message });
  }
});

const WebDavProxySchema = z.object({
  url: z.string().url().max(2048),
  method: z.enum(['PROPFIND', 'PUT', 'GET', 'MKCOL']),
  username: z.string().max(256).optional().default(''),
  password: z.string().max(512).optional().default(''),
  bodyBase64: z.string().max(10_000_000).optional(),
  contentType: z.string().max(128).optional(),
});

app.post('/api/webdav-proxy', async (req, res) => {
  const parsed = WebDavProxySchema.safeParse(req.body);
  if (!parsed.success) {
    res.status(400).json({ error: 'Некорректные параметры запроса WebDAV.' });
    return;
  }
  const { url, method, username, password, bodyBase64, contentType } = parsed.data;
  try {
    const target = new URL(url);
    if (target.protocol !== 'https:' && target.protocol !== 'http:') {
      res.status(400).json({ error: 'Разрешены только протоколы http:// и https://.' });
      return;
    }
    const host = target.hostname.toLowerCase();
    if (
      host === '169.254.169.254' ||
      host.startsWith('169.254.') ||
      host === 'metadata.google.internal' ||
      host === 'metadata.goog' ||
      host === '0.0.0.0' ||
      host === '127.0.0.1' ||
      host === 'localhost'
    ) {
      res.status(403).json({ error: 'Доступ к системным/локальным метаданным заблокирован политикой безопасности.' });
      return;
    }

    const headers: Record<string, string> = {};
    if (username || password) {
      headers['Authorization'] = `Basic ${Buffer.from(`${username}:${password}`, 'utf8').toString('base64')}`;
    }
    if (method === 'PROPFIND') {
      headers['Depth'] = '1';
      headers['Content-Type'] = 'application/xml; charset=utf-8';
    } else if (contentType) {
      headers['Content-Type'] = contentType;
    }

    const fetchBody =
      method === 'PROPFIND'
        ? '<?xml version="1.0" encoding="utf-8"?><d:propfind xmlns:d="DAV:"><d:prop><d:resourcetype/><d:getcontentlength/><d:getlastmodified/></d:prop></d:propfind>'
        : method === 'PUT' && bodyBase64
          ? Buffer.from(bodyBase64, 'base64')
          : undefined;

    const controller = new AbortController();
    const timer = setTimeout(() => controller.abort(), 15_000);
    const upstream = await fetch(target.toString(), {
      method,
      headers,
      body: fetchBody,
      signal: controller.signal,
    }).finally(() => clearTimeout(timer));

    const arrBuf = await upstream.arrayBuffer();
    const buf = Buffer.from(arrBuf);
    res.status(200).json({
      ok: upstream.ok,
      status: upstream.status,
      statusText: upstream.statusText,
      text: method === 'PROPFIND' ? buf.toString('utf8') : undefined,
      bodyBase64: method === 'GET' ? buf.toString('base64') : undefined,
    });
  } catch (err) {
    res.status(502).json({
      error:
        err instanceof Error
          ? `Ошибка соединения с WebDAV: ${err.message}`
          : 'Не удалось связаться с сервером WebDAV.',
    });
  }
});

const LanWsMessageSchema = z.discriminatedUnion('type', [
  z.object({
    type: z.literal('join'),
    room: z.string().regex(/^[A-Za-z0-9_-]{1,48}$/),
    clientId: z.string().min(1).max(64),
    label: z.string().max(64).optional().default('Устройство'),
  }),
  z.object({
    type: z.literal('yjs-update'),
    room: z.string().regex(/^[A-Za-z0-9_-]{1,48}$/),
    clientId: z.string().min(1).max(64),
    updateB64: z.string().min(1).max(1_500_000),
  }),
  z.object({
    type: z.literal('workspace-sync'),
    room: z.string().regex(/^[A-Za-z0-9_-]{1,48}$/),
    clientId: z.string().min(1).max(64),
    senderLabel: z.string().max(64).optional().default('Устройство'),
    payloadJson: z.string().min(2).max(1_800_000),
  }),
  z.object({
    type: z.literal('ping'),
  }),
]);

interface LanSocketEntry {
  ws: WebSocket;
  clientId: string;
  label: string;
}

async function startServer() {
  if (process.env.NODE_ENV !== 'production') {
    const { createServer: createViteServer } = await import('vite');
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distPath = path.resolve(__dirname, 'dist');
    if (fs.existsSync(distPath)) {
      app.use(express.static(distPath));
      app.get('*', (_req, res) => {
        res.sendFile(path.join(distPath, 'index.html'));
      });
    }
  }

  const server = http.createServer(app);
  const wss = new WebSocketServer({
    server,
    path: '/lan-sync',
    maxPayload: 2 * 1024 * 1024,
  });

  const rooms = new Map<string, Map<WebSocket, LanSocketEntry>>();

  const broadcastPresence = (room: string) => {
    const members = rooms.get(room);
    if (!members) return;
    const peers = Array.from(members.values()).map((m) => ({
      clientId: m.clientId,
      label: m.label,
    }));
    const payload = JSON.stringify({ type: 'presence', room, peers });
    for (const entry of members.values()) {
      if (entry.ws.readyState === WebSocket.OPEN) {
        entry.ws.send(payload);
      }
    }
  };

  wss.on('connection', (ws) => {
    let activeRoom: string | null = null;

    ws.on('message', (raw) => {
      let json: unknown;
      try {
        json = JSON.parse(raw.toString('utf8'));
      } catch {
        return;
      }
      const parsed = LanWsMessageSchema.safeParse(json);
      if (!parsed.success) return;

      const msg = parsed.data;
      if (msg.type === 'ping') {
        if (ws.readyState === WebSocket.OPEN) {
          ws.send(JSON.stringify({ type: 'pong' }));
        }
        return;
      }

      if (msg.type === 'join') {
        if (activeRoom && activeRoom !== msg.room) {
          const prevMembers = rooms.get(activeRoom);
          prevMembers?.delete(ws);
          if (prevMembers && prevMembers.size === 0) rooms.delete(activeRoom);
          else broadcastPresence(activeRoom);
        }
        activeRoom = msg.room;
        if (!rooms.has(activeRoom)) rooms.set(activeRoom, new Map());
        rooms.get(activeRoom)!.set(ws, {
          ws,
          clientId: msg.clientId,
          label: msg.label || 'Устройство',
        });
        broadcastPresence(activeRoom);
        return;
      }

      if (msg.type === 'yjs-update' || msg.type === 'workspace-sync') {
        const members = rooms.get(msg.room);
        if (!members) return;
        const relay = JSON.stringify(msg);
        for (const entry of members.values()) {
          if (entry.ws !== ws && entry.ws.readyState === WebSocket.OPEN) {
            entry.ws.send(relay);
          }
        }
      }
    });

    ws.on('close', () => {
      if (!activeRoom) return;
      const members = rooms.get(activeRoom);
      if (!members) return;
      members.delete(ws);
      if (members.size === 0) {
        rooms.delete(activeRoom);
      } else {
        broadcastPresence(activeRoom);
      }
    });
  });

  server.listen(PORT, '0.0.0.0', () => {
    console.log(`OmniOffice Architect v2.0 server running on http://localhost:${PORT} (WS /lan-sync)`);
  });
}

startServer();
