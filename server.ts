import 'dotenv/config';
import express from 'express';
import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';
import JSZip from 'jszip';
import { GoogleGenAI } from '@google/genai';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const PORT = 3000;
const app = express();
app.use(express.json({ limit: '6mb' }));

function getAiClient(): GoogleGenAI {
  const apiKey = process.env.GEMINI_API_KEY;
  if (!apiKey) {
    throw new Error('Не задан GEMINI_API_KEY в настройках окружения.');
  }
  return new GoogleGenAI({
    apiKey,
    httpOptions: { headers: { 'User-Agent': 'aistudio-build' } },
  });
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

const SAFE_SOURCE_DIRS = ['src', 'src-tauri', 'public', 'OmniOffice', '.github'];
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
  res.json({ status: 'ok', service: 'omnioffice-architect' });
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
    } = req.body as {
      mode?: 'word' | 'excel' | 'powerpoint';
      action?: string;
      prompt?: string;
      documentContext?: string;
      model?: string;
      history?: Array<{ role: 'user' | 'assistant'; text: string }>;
    };

    if (!prompt || typeof prompt !== 'string' || !prompt.trim()) {
      res.status(400).json({ error: 'Введите запрос для ИИ-ассистента OmniOffice.' });
      return;
    }

    const ai = getAiClient();
    const safeModel = ALLOWED_FREE_GEMINI_MODELS.has(model) ? model : 'gemini-helium';
    const trimmedContext = typeof documentContext === 'string' ? documentContext.slice(0, 14000) : '';

    const systemInstructionMap: Record<string, string> = {
      word: 'Ты встроенный ИИ-ассистент OmniWord (аналог Microsoft 365 Copilot). Отвечай на русском языке (если пользователь не попросил перевод). Если просят отредактировать, продолжить, резюмировать или создать раздел/таблицу — выдавай чистый, готовый к вставке текст или простой HTML (h2, p, ul/li, table) без markdown-ограждений ```.',
      excel:
        'Ты встроенный ИИ-аналитик OmniExcel (поддерживает 450+ формул Excel на базе HyperFormula + Excel 365 EN/RU: SUM/СУММ, SUMIFS, XLOOKUP/ПРОСМОТРX, XMATCH, LET/ПУСТЬ, SEQUENCE, TAKE, DROP, VSTACK, UNIQUE/УНИК, SORT/СОРТ, FILTER/ФИЛЬТР, VLOOKUP/ВПР, INDEX, MATCH, PMT/ПЛТ, XNPV, XIRR, MDETERM, MMULT, SLOPE, INTERCEPT, FORECAST, CORREL, T.DIST, BINOM.DIST, POISSON.DIST, DATEDIF, YEARFRAC, ERF, BITAND, ROMAN, CONVERT, TEXTSPLIT, WORKDAY и др.). Если пользователь просит формулу — верни на первой строке точную формулу, начинающуюся с "=", а ниже краткое пояснение на русском. Если просят создать таблицу — верни чистую Markdown-таблицу с разделителем "|".',
      powerpoint:
        'Ты встроенный ИИ-дизайнер презентаций OmniSlides. Если просят создать презентацию из нескольких слайдов в JSON — верни валидный JSON-массив объектов {"title","subtitle","body","layout","notes"} (layout: "title" | "bullets" | "metrics" | "table" | "timeline" | "chart"). Для макета "table" пиши строки таблицы через "|". Если просят создать один слайд — верни 4 блока с метками:\nЗАГОЛОВОК: ...\nПОДЗАГОЛОВОК: ...\nТЕЗИСЫ:\n• ...\n• ...\n• ...\nЗАМЕТКИ: ...',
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

    res.json({
      answer,
      provider: 'gemini-free',
      model: safeModel,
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

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`OmniOffice Architect server running on http://localhost:${PORT}`);
  });
}

startServer();
