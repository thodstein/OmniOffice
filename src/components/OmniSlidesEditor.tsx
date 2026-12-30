import { useEffect, useMemo, useRef, useState } from 'react';
import {
  ArrowDown,
  ArrowLeft,
  ArrowRight,
  ArrowUp,
  BarChart3,
  Barcode,
  Camera,
  ClipboardCopy,
  Clock,
  Columns2,
  Copy,
  Crosshair,
  Download,
  Eraser,
  Eye,
  EyeOff,
  FileCode2,
  FileJson,
  FileText,
  GitCommitHorizontal,
  Grid2x2,
  ImagePlus,
  LayoutGrid,
  LayoutTemplate,
  List,
  MessageSquareText,
  Network,
  Palette,
  Pause,
  PenTool,
  Play,
  Plus,
  Presentation,
  QrCode,
  Ratio,
  Search,
  Sigma,
  Sparkles,
  Table as TableIcon,
  Trash2,
  Upload,
  Volume2,
  X,
} from 'lucide-react';
import { KatexFormula } from './KatexFormula';
import {
  MERMAID_SMARTART_PRESETS,
  MermaidDiagram,
  renderMermaidToPngDataUrl,
} from './MermaidDiagram';
import { synthesizeGeminiSpeech } from '../services/aiCopilotService';
import { isNativeTauriRuntime, saveNativeDocument } from '../services/nativeBridge';
import {
  parsePptxBuffer,
  type SlideDocumentItem,
} from '../utils/openXmlCodecs';
import { buildProPptxBlob } from '../utils/pptxDonorCodec';
import { buildSlidesHtmlHandout } from '../utils/wordAnalytics';
import { generateQrCodeDataUrl } from '../utils/wordDiffDonor';
import { buildSlidesPdfBlob } from '../utils/pdfReaderDonor';
import { generateBarcodeDataUrl, type BarcodeFormatType } from '../utils/mailMergeDonor';
import { captureElementToPngDataUrl } from '../utils/offlineOcrDonor';
import { analyzeSlideContrastAndPalette } from '../utils/wave6Donors';
import { SlidesKonvaCanvasModal } from './SlidesKonvaCanvasModal';
import type { DocumentCommandOp } from '../utils/aiDocumentActions';

export interface SlidesDeckState {
  title: string;
  slides: SlideDocumentItem[];
  json: string;
  activeIndex?: number;
}

interface OmniSlidesEditorProps {
  initialTitle?: string;
  initialSlides?: SlideDocumentItem[];
  incomingDeck?: { id: string; title: string; slides: SlideDocumentItem[] } | null;
  onConsumeIncoming?: () => void;
  incomingAppendSlide?: { id: string; slide: SlideDocumentItem } | null;
  onConsumeAppendSlide?: () => void;
  incomingCommands?: { id: string; ops: DocumentCommandOp[] } | null;
  onConsumeCommands?: () => void;
  onOpenProToolkit?: () => void;
  onAskAiForDeck?: (prompt: string) => void;
  onChangeState: (state: SlidesDeckState) => void;
  onNotify: (msg: string) => void;
}

type SlidesRibbonTab = 'Файл' | 'Главная' | 'Вставка' | 'Дизайн и Переходы' | 'Показ слайдов';
type SlideThemeId = 'executive' | 'midnight' | 'emerald' | 'crimson' | 'paper' | 'blueprint';
type SlideLayout = NonNullable<SlideDocumentItem['layout']>;
type SlideTransition = NonNullable<SlideDocumentItem['transition']>;

interface SlideThemeSpec {
  id: SlideThemeId;
  name: string;
  bgClass: string;
  cardBgClass: string;
  titleClass: string;
  subtitleClass: string;
  bodyClass: string;
  accentHex: string;
  swatchBg: string;
  borderClass: string;
}

const SLIDE_THEMES: SlideThemeSpec[] = [
  {
    id: 'executive',
    name: 'Деловая Светлая',
    bgClass: 'bg-white',
    cardBgClass: 'bg-[#F8FAFC] border-[#E2E8F0]',
    titleClass: 'text-[#0F172A]',
    subtitleClass: 'text-[#185ABD]',
    bodyClass: 'text-[#334155]',
    accentHex: '#185ABD',
    swatchBg: '#FFFFFF',
    borderClass: 'border-[#CBD5E1]',
  },
  {
    id: 'midnight',
    name: 'Тёмный Сланец',
    bgClass: 'bg-[#0F172A]',
    cardBgClass: 'bg-[#1E293B] border-[#334155]',
    titleClass: 'text-white',
    subtitleClass: 'text-[#60A5FA]',
    bodyClass: 'text-[#CBD5E1]',
    accentHex: '#3B82F6',
    swatchBg: '#0F172A',
    borderClass: 'border-[#334155]',
  },
  {
    id: 'emerald',
    name: 'Изумрудный Бизнес',
    bgClass: 'bg-[#052E16]',
    cardBgClass: 'bg-[#064E3B] border-[#047857]',
    titleClass: 'text-white',
    subtitleClass: 'text-[#6EE7B7]',
    bodyClass: 'text-[#D1FAE5]',
    accentHex: '#10B981',
    swatchBg: '#064E3B',
    borderClass: 'border-[#047857]',
  },
  {
    id: 'crimson',
    name: 'Терракота Акцент',
    bgClass: 'bg-[#FFF7ED]',
    cardBgClass: 'bg-white border-[#FED7AA]',
    titleClass: 'text-[#431407]',
    subtitleClass: 'text-[#C43E1C]',
    bodyClass: 'text-[#7C2D12]',
    accentHex: '#C43E1C',
    swatchBg: '#C43E1C',
    borderClass: 'border-[#FDBA74]',
  },
  {
    id: 'paper',
    name: 'Редакционная Бумага',
    bgClass: 'bg-[#FAF8F5]',
    cardBgClass: 'bg-[#F3EFE8] border-[#DFD8CC]',
    titleClass: 'text-[#1C1917] font-serif',
    subtitleClass: 'text-[#78716C]',
    bodyClass: 'text-[#44403C]',
    accentHex: '#92400E',
    swatchBg: '#F3EFE8',
    borderClass: 'border-[#D6CFC2]',
  },
  {
    id: 'blueprint',
    name: 'Инженерный Чертёж',
    bgClass: 'bg-[#0C2340]',
    cardBgClass: 'bg-[#13335A] border-[#244E82]',
    titleClass: 'text-[#F0F9FF]',
    subtitleClass: 'text-[#38BDF8]',
    bodyClass: 'text-[#BAE6FD]',
    accentHex: '#38BDF8',
    swatchBg: '#0C2340',
    borderClass: 'border-[#244E82]',
  },
];

const INITIAL_SLIDES: SlideDocumentItem[] = [
  {
    id: 'sl-1',
    title: 'OmniOffice — Нативный Офис',
    subtitle: 'Windows (.exe) и Android (.apk) на ядре Rust + Tauri v2',
    body: '• Минимальное потребление ОЗУ (~35–65 МБ вместо 300+ МБ в Electron)\n• Полная автономность: без привязки к облаку и без Google Play Services\n• Нативные форматы Microsoft Office: .docx, .xlsx, .pptx',
    notes: 'Начните с акцента на автономность, экономию памяти и прямую совместимость с форматами Microsoft Office.',
    layout: 'title',
    transition: 'fade',
  },
  {
    id: 'sl-2',
    title: 'Ключевые показатели ядра Rust',
    subtitle: 'Производительность и ресурсы на целевых платформах',
    body: '35–65 МБ | Потребление ОЗУ в простое\n< 400 мс | Холодный старт приложения\n450+ формул | Движок HyperFormula (EN + RU)\n3 движка ИИ | Gemini Free + Ollama + Windows AI',
    notes: 'Обратите внимание аудитории на карточки KPI — каждая строка формата «Значение | Подпись» автоматически строится как блок метрики.',
    layout: 'metrics',
    transition: 'slide',
  },
  {
    id: 'sl-3',
    title: 'Три модуля в едином пакете',
    subtitle: 'Сравнение десктопных и мобильных сценариев',
    body: 'OmniWord: полноценный WYSIWYG-редактор, таблицы, изображения, структура и экспорт .docx\nOmniExcel: многолистовые книги, VLOOKUP/IFERROR, стили ячеек, сортировка, 3 вида графиков\nOmniSlides: 6 тем оформления, 4 макета, сортировщик слайдов, заметки докладчика и .pptx\nRust + Tauri v2: потоковый разбор OpenXML и атомарное сохранение без потери данных',
    notes: 'В макете «2 колонки» строки автоматически распределяются по левой и правой карточкам.',
    layout: 'two-col',
    transition: 'fade',
  },
  {
    id: 'sl-4',
    title: 'План развёртывания и сборки',
    subtitle: 'Windows 10/11 (x64) и Android 9+ (ARM64)',
    body: '• Локальная сборка Windows: скрипт build-windows.ps1 (.exe / .msi)\n• Локальная сборка Android: скрипт build-android.sh (.apk без GMS)\n• Автоматическая CI-сборка: GitHub Actions (build-windows-android.yml)\n• Опциональный бэкап: выгрузка в «Мой диск / OmniOffice» по клику',
    notes: 'Покажите, что пользователь получает готовые скрипты и CI-пайплайн для мгновенной сборки под обе ОС.',
    layout: 'bullets',
    transition: 'zoom',
  },
];

const STORAGE_KEY_SLIDES = 'omnioffice_pro_slides_v2';

function downloadBlob(blob: Blob, filename: string) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

function formatTimer(seconds: number): string {
  const m = Math.floor(seconds / 60);
  const s = seconds % 60;
  return `${String(m).padStart(2, '0')}:${String(s).padStart(2, '0')}`;
}

const SLIDE_BLUEPRINTS: Array<{
  id: string;
  label: string;
  slide: Omit<SlideDocumentItem, 'id'>;
}> = [
  {
    id: 'bp-roadmap',
    label: 'Таймлайн Q1–Q4',
    slide: {
      title: 'Дорожная карта релиза',
      subtitle: 'Ключевые этапы разработки Q1–Q4',
      body: 'Q1 | Архитектура и ядро Rust\nQ2 | Редакторы Word / Excel / Slides\nQ3 | 305 формул и ИИ Copilot\nQ4 | Релиз Windows .exe и Android .apk',
      notes: 'Подчеркните последовательность этапов и контрольные точки.',
      layout: 'timeline',
      transition: 'slide',
    },
  },
  {
    id: 'bp-chart',
    label: 'Диаграмма роста',
    slide: {
      title: 'Динамика квартальной выручки',
      subtitle: 'Сравнение показателей по кварталам (тыс. ₽)',
      body: 'Q1 2026 | 420\nQ2 2026 | 680\nQ3 2026 | 940\nQ4 2026 | 1350',
      notes: 'Визуальная диаграмма строится автоматически из строк формата «Категория | Число».',
      layout: 'chart',
      transition: 'fade',
    },
  },
  {
    id: 'bp-swot',
    label: 'SWOT-анализ',
    slide: {
      title: 'SWOT-анализ продукта',
      subtitle: 'Сильные и слабые стороны, возможности и риски',
      body: 'Сильные стороны: нативное ядро Rust, 40 МБ ОЗУ, работа офлайн\nВозможности: импортозамещение и корпоративный рынок Windows/Android\nСлабые стороны: необходимость сборки под разные ABI\nУгрозы: высокая конкуренция среди облачных офисных пакетов',
      notes: 'Пройдитесь по каждому квадранту сверху вниз.',
      layout: 'two-col',
      transition: 'fade',
    },
  },
  {
    id: 'bp-kpi',
    label: 'KPI Дашборд',
    slide: {
      title: 'Ключевые показатели квартала',
      subtitle: 'Операционные и финансовые метрики',
      body: '+38% | Рост производительности\n99.9% | Стабильность работы офлайн\n305 | Формул в движке OmniExcel\n0 ₽ | Затраты на сторонние облака',
      notes: 'Уделите внимание экономии бюджета и росту скорости.',
      layout: 'metrics',
      transition: 'zoom',
    },
  },
  {
    id: 'bp-compare',
    label: 'Сравнение',
    slide: {
      title: 'Сравнение архитектур',
      subtitle: 'Rust + Tauri v2 против классических Electron-приложений',
      body: 'OmniOffice (Rust): ~45 МБ ОЗУ, инсталлятор 8 МБ, запуск <0.4 сек\nElectron-аналоги: 320+ МБ ОЗУ, инсталлятор 140 МБ, запуск 2.5 сек\nБезопасность: атомарная запись и локальное шифрование\nЗависимость: 0% привязки к Google Play Services',
      notes: 'Сравните потребление ресурсов и скорость отклика.',
      layout: 'two-col',
      transition: 'slide',
    },
  },
  {
    id: 'bp-team',
    label: 'Команда',
    slide: {
      title: 'Команда и зоны ответственности',
      subtitle: 'Распределение ключевых ролей проекта',
      body: '• Системное ядро Rust: OpenXML-парсеры, файловая система и сборка\n• Интерфейс и UX: единый стандарт Microsoft Office (Windows + Android)\n• QA и Автотесты: проверка форматов .docx / .xlsx / .pptx и производительности',
      notes: 'Представьте ключевых участников.',
      layout: 'bullets',
      transition: 'fade',
    },
  },
  {
    id: 'bp-outro',
    label: 'Итоги и контакты',
    slide: {
      title: 'Спасибо за внимание!',
      subtitle: 'Готовы к вопросам и демонстрации сборки',
      body: '• Репозиторий и скрипты сборки: Windows (.exe) и Android (.apk)\n• Поддержка стандартов: OpenXML (.docx / .xlsx / .pptx)\n• Контакт для обратной связи: команда OmniOffice',
      notes: 'Оставьте этот слайд на экране на время сессии вопросов и ответов.',
      layout: 'title',
      transition: 'fade',
    },
  },
  {
    id: 'bp-plan-fact',
    label: 'План / Факт',
    slide: {
      title: 'Выполнение бюджета: План / Факт',
      subtitle: 'Исполнение ключевых статей расходов (тыс. ₽)',
      body: 'Инфраструктура (Факт) | 410\nРазработка Rust (Факт) | 780\nМаркетинг (Факт) | 310\nРезерв Q4 | 190',
      notes: 'Сравните фактическое исполнение по статьям и резерв на следующий квартал.',
      layout: 'chart',
      transition: 'slide',
    },
  },
  {
    id: 'bp-risks',
    label: 'Матрица рисков',
    slide: {
      title: 'Ключевые риски и меры снижения',
      subtitle: 'Оценка вероятности и план митигации',
      body: 'Риск: рост нагрузки на локальный диск → Мера: атомарная запись и проверка контрольных сумм Rust\nРиск: отсутствие интернета в поездке → Мера: 100% офлайн-режим + локальный ИИ Ollama\nРиск: несовместимость форматов → Мера: строгий стандарт OpenXML (.docx / .xlsx / .pptx)\nРиск: ошибки в формулах → Мера: движок HyperFormula (450+ функций) с подсказками',
      notes: 'Для каждого риска обозначьте конкретную техническую меру защиты.',
      layout: 'two-col',
      transition: 'fade',
    },
  },
  {
    id: 'bp-table',
    label: 'Таблица сравнения',
    slide: {
      title: 'Сравнительная таблица модулей',
      subtitle: 'Open-Source движки в ядре OmniOffice',
      body: 'Модуль | Движок-донор | Ключевая возможность\nOmniWord | TipTap + Mammoth + KaTeX | WYSIWYG, .docx, LaTeX-уравнения\nOmniExcel | HyperFormula + SheetJS | 450+ формул, .xlsx/.xls/.ods\nOmniSlides | PptxGenJS + KaTeX | Нативные графики и таблицы .pptx',
      notes: 'Таблица экспортируется в настоящий Microsoft PowerPoint как нативный объект таблицы.',
      layout: 'table',
      transition: 'fade',
    },
  },
];

const ACCENT_PRESETS = ['#185ABD', '#C43E1C', '#107C41', '#7C3AED', '#0284C7', '#D97706'];

function buildStandaloneSlideshowHtml(title: string, slides: SlideDocumentItem[], accentHex: string): string {
  const esc = (s: string) =>
    s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const slidesJson = JSON.stringify(slides).replace(/</g, '\\u003c');
  return `<!doctype html>
<html lang="ru">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width,initial-scale=1" />
  <title>${esc(title)} — Интерактивный показ OmniSlides</title>
  <style>
    *{box-sizing:border-box;margin:0;padding:0}
    body{font-family:system-ui,-apple-system,Segoe UI,sans-serif;background:#0f172a;color:#0f172a;height:100vh;display:flex;flex-direction:column}
    .stage{flex:1;display:flex;align-items:center;justify-content:center;padding:24px}
    .slide{width:100%;max-width:1040px;aspect-ratio:16/9;background:#fff;border-radius:12px;border-top:8px solid ${accentHex};padding:48px 56px;display:flex;flex-direction:column;justify-content:space-between;box-shadow:0 24px 60px rgba(0,0,0,.45);overflow:auto}
    h1{font-size:clamp(24px,3.2vw,42px);margin-bottom:10px}
    .sub{font-size:clamp(15px,1.8vw,22px);color:${accentHex};margin-bottom:24px;font-weight:600}
    .body p{font-size:clamp(14px,1.4vw,20px);line-height:1.65;margin-bottom:10px;color:#334155}
    .grid2{display:grid;grid-template-columns:repeat(auto-fit,minmax(240px,1fr));gap:16px}
    .card{background:#f8fafc;border:1px solid #e2e8f0;border-radius:8px;padding:16px}
    .kpi{font-size:clamp(22px,2.4vw,32px);font-weight:800;color:${accentHex};margin-bottom:4px}
    .bar-row{margin-bottom:12px}
    .bar-head{display:flex;justify-content:space-between;font-size:14px;font-weight:600;margin-bottom:4px}
    .bar-track{height:14px;background:#e2e8f0;border-radius:4px;overflow:hidden}
    .bar-fill{height:100%;background:${accentHex}}
    .bar{background:#020617;color:#fff;padding:10px 20px;display:flex;justify-content:space-between;align-items:center;font-size:13px}
    button{background:${accentHex};color:#fff;border:none;border-radius:6px;padding:7px 14px;font-weight:600;cursor:pointer}
    button:disabled{opacity:.35;cursor:default}
  </style>
</head>
<body>
  <div class="stage"><div class="slide" id="slide"></div></div>
  <div class="bar">
    <span id="counter"></span>
    <div>
      <button id="prev">← Назад</button>
      <button id="next">Далее →</button>
    </div>
  </div>
  <script>
    const slides = ${slidesJson};
    let idx = 0;
    const escHtml = v => String(v || '').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
    const renderBody = (s) => {
      const lines = (s.body || '').split(/\\r?\\n/).map(x => x.trim()).filter(Boolean);
      if (s.layout === 'metrics') {
        return '<div class="grid2">' + lines.map(l => {
          const parts = l.split('|');
          return '<div class="card"><div class="kpi">' + escHtml((parts[0]||'').trim()) + '</div><div>' + escHtml(parts.slice(1).join('|').trim() || 'Показатель') + '</div></div>';
        }).join('') + '</div>';
      }
      if (s.layout === 'timeline') {
        return '<div class="grid2">' + lines.map((l, i) => {
          const parts = l.split('|');
          return '<div class="card"><div style="font-weight:700;color:${accentHex};margin-bottom:6px">' + (i+1) + '. ' + escHtml((parts[0]||'Этап').trim()) + '</div><div>' + escHtml(parts.slice(1).join('|').trim()) + '</div></div>';
        }).join('') + '</div>';
      }
      if (s.layout === 'chart') {
        const items = lines.map((l, i) => {
          const parts = l.split('|');
          const num = parseFloat(String(parts[1] || '0').replace(/[^\\d.,-]/g,'').replace(',','.')) || 0;
          return { label: (parts[0] || ('Пункт ' + (i+1))).trim(), val: num };
        });
        const max = Math.max(1, ...items.map(x => Math.abs(x.val)));
        return items.map(x => {
          const pct = Math.max(6, Math.round(Math.abs(x.val) / max * 100));
          return '<div class="bar-row"><div class="bar-head"><span>' + escHtml(x.label) + '</span><span>' + x.val.toLocaleString('ru-RU') + '</span></div><div class="bar-track"><div class="bar-fill" style="width:' + pct + '%"></div></div></div>';
        }).join('');
      }
      return lines.map(l => '<p>' + escHtml(l) + '</p>').join('');
    };
    const render = () => {
      const s = slides[idx] || {};
      document.getElementById('slide').innerHTML =
        '<div><h1>' + escHtml(s.title) + '</h1>' +
        '<div class="sub">' + escHtml(s.subtitle) + '</div>' +
        '<div class="body">' + renderBody(s) + '</div></div>' +
        '<div style="font-size:12px;color:#64748b;display:flex;justify-content:space-between"><span>${esc(title)}</span><span>' + (idx+1) + ' / ' + slides.length + '</span></div>';
      document.getElementById('counter').textContent = 'Слайд ' + (idx+1) + ' из ' + slides.length + ' (← / →)';
      document.getElementById('prev').disabled = idx === 0;
      document.getElementById('next').disabled = idx >= slides.length - 1;
    };
    document.getElementById('prev').onclick = () => { if (idx > 0) { idx--; render(); } };
    document.getElementById('next').onclick = () => { if (idx < slides.length - 1) { idx++; render(); } };
    window.addEventListener('keydown', e => {
      if (e.key === 'ArrowRight' || e.key === ' ') { if (idx < slides.length - 1) { idx++; render(); } }
      if (e.key === 'ArrowLeft') { if (idx > 0) { idx--; render(); } }
    });
    render();
  </script>
</body>
</html>`;
}

export function OmniSlidesEditor({
  initialTitle,
  initialSlides,
  incomingDeck,
  onConsumeIncoming,
  incomingAppendSlide,
  onConsumeAppendSlide,
  incomingCommands,
  onConsumeCommands,
  onOpenProToolkit,
  onAskAiForDeck,
  onChangeState,
  onNotify,
}: OmniSlidesEditorProps) {
  const saved = useMemo(() => {
    try {
      const raw = localStorage.getItem(STORAGE_KEY_SLIDES);
      if (!raw) return null;
      return JSON.parse(raw) as {
        title?: string;
        slides?: SlideDocumentItem[];
        themeId?: SlideThemeId;
        customAccent?: string;
        aspectRatio?: '16:9' | '4:3';
        slideFooter?: string;
        showSlideNumbers?: boolean;
      };
    } catch {
      return null;
    }
  }, []);

  const [docTitle, setDocTitle] = useState(
    initialTitle || saved?.title || 'Презентация_OmniOffice'
  );
  const [slides, setSlides] = useState<SlideDocumentItem[]>(
    initialSlides && initialSlides.length > 0
      ? initialSlides
      : saved?.slides && saved.slides.length > 0
        ? saved.slides
        : INITIAL_SLIDES
  );
  const [activeIndex, setActiveIndex] = useState(0);
  const [themeId, setThemeId] = useState<SlideThemeId>(saved?.themeId || 'executive');
  const [customAccent, setCustomAccent] = useState<string>(saved?.customAccent || '');
  const [aspectRatio, setAspectRatio] = useState<'16:9' | '4:3'>(saved?.aspectRatio || '16:9');
  const [slideFooter, setSlideFooter] = useState<string>(saved?.slideFooter || '');
  const [showSlideNumbers, setShowSlideNumbers] = useState<boolean>(saved?.showSlideNumbers ?? true);
  const [slideFilter, setSlideFilter] = useState<string>('');
  const [deckFont, setDeckFont] = useState<'sans' | 'serif' | 'mono'>('sans');
  const [ribbonTab, setRibbonTab] = useState<SlidesRibbonTab>('Главная');
  const [sorterOpen, setSorterOpen] = useState(false);
  const [notesOpen, setNotesOpen] = useState(true);
  const [presenting, setPresenting] = useState(false);
  const [presenterNotesVisible, setPresenterNotesVisible] = useState(true);
  const [presenterTool, setPresenterTool] = useState<'none' | 'laser' | 'pen'>('none');
  const [laserPos, setLaserPos] = useState<{ x: number; y: number } | null>(null);
  const [penStrokes, setPenStrokes] = useState<string[]>([]);
  const [isDrawing, setIsDrawing] = useState(false);
  const [autoPlay, setAutoPlay] = useState(false);
  const [elapsedSec, setElapsedSec] = useState(0);
  const [transitionKey, setTransitionKey] = useState(0);
  const [showGuides, setShowGuides] = useState(false);
  const [secPerSlide, setSecPerSlide] = useState<number>(45);
  const [masterLogo, setMasterLogo] = useState<string>('OmniOffice');
  const [showSlideEqBar, setShowSlideEqBar] = useState(false);
  const [slideEqDraft, setSlideEqDraft] = useState('E = mc^2 \\quad \\text{и} \\quad \\text{NPV} = \\sum_{t=1}^{n} \\frac{CF_t}{(1+r)^t}');
  const [showSlideSmartArt, setShowSlideSmartArt] = useState(false);
  const [slideMermaidCode, setSlideMermaidCode] = useState(MERMAID_SMARTART_PRESETS[0].code);
  const [showSlideQr, setShowSlideQr] = useState(false);
  const [slideQrText, setSlideQrText] = useState('https://omnioffice.app');
  const [showSlideBarcode, setShowSlideBarcode] = useState(false);
  const [showKonvaModal, setShowKonvaModal] = useState(false);
  const [slideBarcodeValue, setSlideBarcodeValue] = useState('OMNIOFFICE-2026');
  const [slideBarcodeFormat, setSlideBarcodeFormat] = useState<BarcodeFormatType>('CODE128');
  const [isSlideTtsBusy, setIsSlideTtsBusy] = useState(false);
  const [slideTtsUrl, setSlideTtsUrl] = useState<string | null>(null);

  const importPptxInputRef = useRef<HTMLInputElement | null>(null);
  const importJsonInputRef = useRef<HTMLInputElement | null>(null);
  const insertImageInputRef = useRef<HTMLInputElement | null>(null);
  const presenterStageRef = useRef<HTMLDivElement | null>(null);
  const slideStageRef = useRef<HTMLDivElement | null>(null);

  const visibleSlidesCount = slides.filter((s) => !s.hidden).length || slides.length;
  const totalEstimatedSec = visibleSlidesCount * secPerSlide;

  const safeIndex = Math.min(activeIndex, Math.max(0, slides.length - 1));
  const activeSlide = slides[safeIndex] || slides[0];
  const nextSlide = safeIndex < slides.length - 1 ? slides[safeIndex + 1] : null;
  const baseTheme = SLIDE_THEMES.find((t) => t.id === themeId) || SLIDE_THEMES[0];
  const theme = useMemo(
    () => ({ ...baseTheme, accentHex: customAccent || baseTheme.accentHex }),
    [baseTheme, customAccent]
  );

  // Consume incoming .pptx file
  useEffect(() => {
    if (!incomingDeck) return;
    const cleanTitle = incomingDeck.title.replace(/\.pptx$/i, '');
    setDocTitle(cleanTitle || 'Презентация');
    setSlides(
      incomingDeck.slides.length > 0
        ? incomingDeck.slides.map((s) => ({
            ...s,
            layout: s.layout || 'bullets',
            transition: s.transition || 'fade',
          }))
        : INITIAL_SLIDES
    );
    setActiveIndex(0);
    setSorterOpen(false);
    onConsumeIncoming?.();
  }, [incomingDeck, onConsumeIncoming]);

  // Append cross-app KPI slide sent from OmniExcel
  useEffect(() => {
    if (!incomingAppendSlide) return;
    setSlides((prev) => [...prev, incomingAppendSlide.slide]);
    setActiveIndex(slides.length);
    setSorterOpen(false);
    onConsumeAppendSlide?.();
  }, [incomingAppendSlide, onConsumeAppendSlide, slides.length]);

  // Execute batch AI direct presentation commands
  useEffect(() => {
    if (!incomingCommands || incomingCommands.ops.length === 0) return;
    let nextIdx = safeIndex;
    setSlides((prevSlides) => {
      let next = prevSlides.map((s) => ({ ...s }));
      for (const op of incomingCommands.ops) {
        if (op.type === 'slides_update_active') {
          const cur = next[nextIdx];
          if (cur) {
            next[nextIdx] = {
              ...cur,
              ...(op.title !== undefined ? { title: op.title } : {}),
              ...(op.subtitle !== undefined ? { subtitle: op.subtitle } : {}),
              ...(op.body !== undefined ? { body: op.body } : {}),
              ...(op.notes !== undefined ? { notes: op.notes } : {}),
              ...(op.layout ? { layout: op.layout } : {}),
            };
          }
        } else if (op.type === 'slides_add_slide') {
          next.push({
            id: `ai-sl-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
            title: op.title,
            subtitle: op.subtitle || '',
            body: op.body,
            layout: op.layout || 'bullets',
            notes: op.notes || '',
            transition: 'fade',
          });
          nextIdx = next.length - 1;
        } else if (op.type === 'slides_replace_deck') {
          if (op.title) setDocTitle(op.title);
          next = op.slides.map((s, i) => ({
            id: `ai-deck-${Date.now()}-${i}`,
            title: s.title,
            subtitle: s.subtitle || '',
            body: s.body,
            layout: s.layout || 'bullets',
            notes: s.notes || '',
            transition: 'fade',
          }));
          nextIdx = 0;
        } else if (op.type === 'slides_set_theme') {
          setThemeId(op.themeId);
          setCustomAccent('');
        } else if (op.type === 'slides_navigate') {
          if (op.direction === 'next') nextIdx = Math.min(next.length - 1, safeIndex + 1);
          else if (op.direction === 'prev') nextIdx = Math.max(0, safeIndex - 1);
          else if (op.direction === 'first') nextIdx = 0;
          else if (op.direction === 'last') nextIdx = Math.max(0, next.length - 1);
          else if (op.direction === 'jump' && typeof op.slideIndex === 'number') {
            nextIdx = Math.max(0, Math.min(next.length - 1, op.slideIndex - 1));
          }
        } else if (op.type === 'slides_present') {
          setPresenting(op.enter !== false);
        }
      }
      return next;
    });
    setActiveIndex(nextIdx);
    onConsumeCommands?.();
  }, [incomingCommands, safeIndex, onConsumeCommands]);

  // Persist to localStorage and notify parent App
  useEffect(() => {
    const json = JSON.stringify(slides, null, 2);
    onChangeState({ title: docTitle, slides, json, activeIndex: safeIndex });
    try {
      localStorage.setItem(
        STORAGE_KEY_SLIDES,
        JSON.stringify({
          title: docTitle,
          slides,
          themeId,
          customAccent,
          aspectRatio,
          slideFooter,
          showSlideNumbers,
        })
      );
    } catch {
      // ignore quota errors
    }
  }, [docTitle, slides, safeIndex, themeId, customAccent, aspectRatio, slideFooter, showSlideNumbers, onChangeState]);

  // Trigger transition animation key & clear pen strokes on slide change
  useEffect(() => {
    setTransitionKey((k) => k + 1);
    setPenStrokes([]);
  }, [safeIndex]);

  // Presenter mode timer & keyboard navigation
  useEffect(() => {
    if (!presenting) {
      setAutoPlay(false);
      setElapsedSec(0);
      return;
    }

    const timer = window.setInterval(() => {
      setElapsedSec((prev) => prev + 1);
    }, 1000);

    const findNextVisible = (from: number, step: 1 | -1) => {
      let cur = from + step;
      while (cur >= 0 && cur < slides.length && slides[cur]?.hidden) {
        cur += step;
      }
      if (cur >= 0 && cur < slides.length) return cur;
      return from;
    };

    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        setPresenting(false);
      } else if (e.key === 'ArrowRight' || e.key === ' ' || e.key === 'PageDown') {
        e.preventDefault();
        setActiveIndex((idx) => findNextVisible(idx, 1));
      } else if (e.key === 'ArrowLeft' || e.key === 'PageUp') {
        e.preventDefault();
        setActiveIndex((idx) => findNextVisible(idx, -1));
      } else if (e.key.toLowerCase() === 'n') {
        setPresenterNotesVisible((v) => !v);
      }
    };

    window.addEventListener('keydown', onKeyDown);
    return () => {
      window.clearInterval(timer);
      window.removeEventListener('keydown', onKeyDown);
    };
  }, [presenting, slides]);

  // Auto-play 5s in presenter mode
  useEffect(() => {
    if (!presenting || !autoPlay) return;
    const id = window.setInterval(() => {
      setActiveIndex((idx) => (idx + 1 >= slides.length ? 0 : idx + 1));
    }, 5000);
    return () => window.clearInterval(id);
  }, [presenting, autoPlay, slides.length]);

  const updateActiveSlide = (patch: Partial<SlideDocumentItem>) => {
    setSlides((prev) =>
      prev.map((sl, idx) => (idx === safeIndex ? { ...sl, ...patch } : sl))
    );
  };

  const addSlide = (layout: SlideLayout = 'bullets') => {
    const num = slides.length + 1;
    const defaultBody =
      layout === 'metrics'
        ? '98% | Доступность\n42 МБ | Память ОЗУ\n0.3 сек | Отклик\n2 ОС | Windows + Android'
        : layout === 'two-col'
          ? 'Левый тезис 1: ключевой результат\nПравый тезис 1: план действий\nЛевый тезис 2: техническая база\nПравый тезис 2: контрольная дата'
          : '• Первый ключевой пункт\n• Второй важный аргумент\n• Итоговый вывод слайда';

    const newSlide: SlideDocumentItem = {
      id: `sl-${Date.now()}`,
      title: layout === 'title' ? `Раздел ${num}` : `Новый слайд ${num}`,
      subtitle: 'Подзаголовок слайда',
      body: defaultBody,
      notes: '',
      layout,
      transition: activeSlide?.transition || 'fade',
    };
    const nextIdx = safeIndex + 1;
    setSlides((prev) => [...prev.slice(0, nextIdx), newSlide, ...prev.slice(nextIdx)]);
    setActiveIndex(nextIdx);
    onNotify(`Добавлен слайд №${nextIdx + 1}.`);
  };

  const duplicateSlide = (idxToDup: number = safeIndex) => {
    const src = slides[idxToDup];
    if (!src) return;
    const copy: SlideDocumentItem = {
      ...src,
      id: `sl-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
      title: `${src.title} (копия)`,
    };
    setSlides((prev) => [
      ...prev.slice(0, idxToDup + 1),
      copy,
      ...prev.slice(idxToDup + 1),
    ]);
    setActiveIndex(idxToDup + 1);
    onNotify('Слайд дублирован.');
  };

  const deleteSlide = (idxToDel: number = safeIndex) => {
    if (slides.length <= 1) {
      onNotify('В презентации должен оставаться хотя бы один слайд.');
      return;
    }
    setSlides((prev) => prev.filter((_, i) => i !== idxToDel));
    setActiveIndex((prev) => Math.max(0, prev >= idxToDel ? prev - 1 : prev));
    onNotify('Слайд удалён.');
  };

  const moveSlide = (fromIdx: number, direction: -1 | 1) => {
    const toIdx = fromIdx + direction;
    if (toIdx < 0 || toIdx >= slides.length) return;
    setSlides((prev) => {
      const next = [...prev];
      const [item] = next.splice(fromIdx, 1);
      next.splice(toIdx, 0, item);
      return next;
    });
    setActiveIndex(toIdx);
  };

  const handleImportPptx = async (file: File) => {
    try {
      const buf = await file.arrayBuffer();
      const parsed = await parsePptxBuffer(buf);
      if (parsed.length === 0) {
        onNotify('В выбранном файле .pptx не найдено слайдов.');
        return;
      }
      setDocTitle(file.name.replace(/\.pptx$/i, ''));
      setSlides(parsed.map((s) => ({ ...s, layout: s.layout || 'bullets', transition: 'fade' })));
      setActiveIndex(0);
      onNotify(`Импортирована презентация «${file.name}» (${parsed.length} сл.).`);
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Ошибка импорта .pptx.');
    }
  };

  const handleExportPptx = async () => {
    try {
      const darkThemes: SlideThemeId[] = ['midnight', 'emerald', 'blueprint'];
      const isDark = darkThemes.includes(themeId);
      const blob = await buildProPptxBlob(slides, {
        title: docTitle.trim() || 'Презентация',
        aspectRatio,
        bgHex: theme.swatchBg,
        titleHex: isDark ? '#F8FAFC' : '#0F172A',
        bodyHex: isDark ? '#CBD5E1' : '#334155',
        accentHex: theme.accentHex,
        masterLogo,
        footerText: slideFooter.trim() || docTitle,
        showSlideNumbers,
      });
      const fname = `${docTitle.trim() || 'Презентация'}.pptx`;
      if (isNativeTauriRuntime()) {
        const bytes = new Uint8Array(await blob.arrayBuffer());
        const savedPath = await saveNativeDocument(fname, bytes);
        onNotify(`Сохранено через Rust-ядро: ${savedPath}`);
      } else {
        downloadBlob(blob, fname);
        onNotify(`Презентация «${fname}» экспортирована через PptxGenJS (нативные графики, таблицы и заметки).`);
      }
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Ошибка экспорта .pptx.');
    }
  };

  const handleExportSlidesPdf = async () => {
    try {
      const blob = await buildSlidesPdfBlob(docTitle.trim() || 'Презентация', slides, {
        accentHex: theme.accentHex,
        footerText: slideFooter.trim() || docTitle,
        showSlideNumbers,
      });
      const fname = `${docTitle.trim() || 'Презентация'}.pdf`;
      if (isNativeTauriRuntime()) {
        const bytes = new Uint8Array(await blob.arrayBuffer());
        const savedPath = await saveNativeDocument(fname, bytes);
        onNotify(`PDF 16:9 сохранён через Rust-ядро: ${savedPath}`);
      } else {
        downloadBlob(blob, fname);
        onNotify(`Презентация «${fname}» экспортирована в бинарный 16:9 PDF (pdf-lib).`);
      }
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Ошибка экспорта в PDF.');
    }
  };

  const handleInsertBarcodeOnSlide = () => {
    const clean = slideBarcodeValue.trim();
    if (!clean) {
      onNotify('Введите код для генерации штрихкода.');
      return;
    }
    try {
      const dataUrl = generateBarcodeDataUrl(clean, slideBarcodeFormat);
      updateActiveSlide({ imageDataUrl: dataUrl });
      setShowSlideBarcode(false);
      onNotify(`Штрихкод ${slideBarcodeFormat} (${clean}) вставлен на слайд №${safeIndex + 1}.`);
    } catch (err) {
      onNotify(
        err instanceof Error
          ? `Ошибка штрихкода (${slideBarcodeFormat}): ${err.message}`
          : 'Не удалось сгенерировать штрихкод. Проверьте формат значения.'
      );
    }
  };

  const handleExportHandout = () => {
    const html = buildSlidesHtmlHandout(docTitle, slides);
    downloadBlob(
      new Blob([html], { type: 'text/html;charset=utf-8' }),
      `${docTitle.trim() || 'Презентация'}_раздатка.html`
    );
    onNotify('Раздаточный материал (.html для печати) сохранён.');
  };

  const handleExportStandaloneSlideshow = () => {
    const html = buildStandaloneSlideshowHtml(docTitle, slides, theme.accentHex);
    downloadBlob(
      new Blob([html], { type: 'text/html;charset=utf-8' }),
      `${docTitle.trim() || 'Презентация'}_slideshow.html`
    );
    onNotify('Интерактивная презентация (.html) сохранена — открывается в любом браузере офлайн.');
  };

  const handleExportSpeakerScript = () => {
    const script = slides
      .map(
        (sl, i) =>
          `=== СЛАЙД ${i + 1}: ${sl.title} ===\nПодзаголовок: ${sl.subtitle || '—'}\nЗаметки докладчика:\n${
            sl.notes?.trim() || '(нет заметок)'
          }\n`
      )
      .join('\n');
    downloadBlob(
      new Blob([script], { type: 'text/plain;charset=utf-8' }),
      `${docTitle.trim() || 'Презентация'}_сценарий.txt`
    );
    onNotify('Сценарий выступления (.txt) экспортирован.');
  };

  const handleCopySlideMarkdown = async () => {
    if (!activeSlide) return;
    const md = [
      `# ${activeSlide.title}`,
      activeSlide.subtitle ? `### ${activeSlide.subtitle}` : '',
      '',
      activeSlide.body,
      activeSlide.notes?.trim() ? `\n> Заметки докладчика: ${activeSlide.notes.trim()}` : '',
    ]
      .filter((line, idx) => line !== '' || idx === 2)
      .join('\n');
    try {
      await navigator.clipboard.writeText(md);
      onNotify(`Слайд ${safeIndex + 1} скопирован в буфер как Markdown.`);
    } catch {
      downloadBlob(
        new Blob([md], { type: 'text/markdown;charset=utf-8' }),
        `slide_${safeIndex + 1}.md`
      );
      onNotify(`Слайд ${safeIndex + 1} сохранён как slide_${safeIndex + 1}.md.`);
    }
  };

  const handleExportSlidePng = async () => {
    if (!slideStageRef.current) {
      onNotify('Откройте режим редактирования слайда для снимка HD.');
      return;
    }
    try {
      const dataUrl = await captureElementToPngDataUrl(slideStageRef.current, 2);
      const baseName = `${docTitle.trim() || 'Presentation'}_slide_${safeIndex + 1}.png`;
      if (isNativeTauriRuntime()) {
        const res = await fetch(dataUrl);
        const bytes = new Uint8Array(await res.arrayBuffer());
        await saveNativeDocument(baseName, bytes);
        onNotify(`HD-снимок слайда сохранён на диск: ${baseName}`);
      } else {
        const a = document.createElement('a');
        a.href = dataUrl;
        a.download = baseName;
        a.click();
        onNotify(`Скачан HD-снимок слайда (2× PNG): ${baseName}`);
      }
    } catch (err) {
      onNotify(`Ошибка экспорта PNG: ${err instanceof Error ? err.message : 'неизвестно'}`);
    }
  };

  const handleImportJsonDeck = async (file: File) => {
    try {
      const raw = await file.text();
      const parsed = JSON.parse(raw) as unknown;
      const arr = Array.isArray(parsed)
        ? parsed
        : parsed && typeof parsed === 'object' && Array.isArray((parsed as { slides?: unknown[] }).slides)
          ? (parsed as { slides: unknown[] }).slides
          : [];
      const valid: SlideDocumentItem[] = arr
        .filter((item): item is Record<string, unknown> => Boolean(item && typeof item === 'object'))
        .map((item, idx) => ({
          id: `sl-json-${Date.now()}-${idx}`,
          title: String(item.title || `Слайд ${idx + 1}`),
          subtitle: String(item.subtitle || ''),
          body: String(item.body || ''),
          notes: String(item.notes || ''),
          layout: (['title', 'bullets', 'two-col', 'metrics', 'timeline', 'chart', 'table'].includes(String(item.layout))
            ? item.layout
            : 'bullets') as SlideLayout,
          transition: 'fade',
        }));
      if (valid.length === 0) {
        onNotify('JSON-файл не содержит корректного массива слайдов.');
        return;
      }
      setDocTitle(file.name.replace(/\.json$/i, ''));
      setSlides(valid);
      setActiveIndex(0);
      onNotify(`Импортирована JSON-презентация «${file.name}» (${valid.length} сл.).`);
    } catch {
      onNotify('Ошибка чтения JSON-файла презентации.');
    }
  };

  const insertBlueprintSlide = (bp: (typeof SLIDE_BLUEPRINTS)[number]) => {
    const newSlide: SlideDocumentItem = {
      ...bp.slide,
      id: `sl-bp-${Date.now()}-${Math.random().toString(36).slice(2, 5)}`,
    };
    const nextIdx = safeIndex + 1;
    setSlides((prev) => [...prev.slice(0, nextIdx), newSlide, ...prev.slice(nextIdx)]);
    setActiveIndex(nextIdx);
    onNotify(`Вставлен шаблон слайда «${bp.label}».`);
  };

  const handleInsertImage = (file: File) => {
    const reader = new FileReader();
    reader.onload = () => {
      if (typeof reader.result === 'string') {
        updateActiveSlide({ imageDataUrl: reader.result });
        onNotify(`Изображение «${file.name}» добавлено на слайд.`);
      }
    };
    reader.readAsDataURL(file);
  };

  const applyTransitionToAll = (transition: SlideTransition) => {
    setSlides((prev) => prev.map((s) => ({ ...s, transition })));
    onNotify(`Переход применён ко всем слайдам (${slides.length}).`);
  };

  const handleInsertSmartArtOnSlide = async () => {
    try {
      const pngDataUrl = await renderMermaidToPngDataUrl(slideMermaidCode);
      const nextLayout: SlideLayout =
        activeSlide?.layout === 'bullets' || activeSlide?.layout === 'title'
          ? activeSlide.layout
          : 'bullets';
      updateActiveSlide({ imageDataUrl: pngDataUrl, layout: nextLayout });
      setShowSlideSmartArt(false);
      onNotify('Диаграмма SmartArt (Mermaid) вставлена на слайд в высоком разрешении.');
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Ошибка рендера диаграммы SmartArt.');
    }
  };

  const handleInsertQrOnSlide = async () => {
    const clean = slideQrText.trim();
    if (!clean) return;
    try {
      const qrPng = await generateQrCodeDataUrl(clean);
      const nextLayout: SlideLayout =
        activeSlide?.layout === 'bullets' || activeSlide?.layout === 'title'
          ? activeSlide.layout
          : 'bullets';
      updateActiveSlide({ imageDataUrl: qrPng, layout: nextLayout });
      setShowSlideQr(false);
      onNotify('QR-код вставлен на слайд (экспортируется в .pptx).');
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Ошибка генерации QR-кода.');
    }
  };

  const handleSynthesizeSlideSpeech = async () => {
    if (!activeSlide) return;
    const textToSpeak = (
      activeSlide.notes?.trim() ||
      `${activeSlide.title}. ${activeSlide.subtitle || ''}. ${activeSlide.body}`
    ).trim();
    if (!textToSpeak) {
      onNotify('На слайде нет текста или заметок для озвучки.');
      return;
    }
    setIsSlideTtsBusy(true);
    try {
      const tts = await synthesizeGeminiSpeech({ text: textToSpeak });
      setSlideTtsUrl(tts.audioDataUrl);
      onNotify(`Озвучка слайда №${safeIndex + 1} готова (Gemini Neural TTS).`);
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Ошибка озвучки Gemini TTS.');
    } finally {
      setIsSlideTtsBusy(false);
    }
  };

  const renderSlideBodyVisual = (slide: SlideDocumentItem, compact = false) => {
    const lines = (slide.body || '')
      .split(/\r?\n/)
      .map((l) => l.trim())
      .filter(Boolean);
    const layout: SlideLayout = slide.layout || 'bullets';

    if (layout === 'metrics') {
      const cards = lines.map((line) => {
        const [val, ...rest] = line.split('|');
        return {
          val: (val || '').trim(),
          label: rest.join('|').trim() || 'Показатель',
        };
      });
      return (
        <div className={`grid ${compact ? 'grid-cols-2 gap-1.5' : 'grid-cols-1 sm:grid-cols-2 gap-3'} mt-3`}>
          {cards.slice(0, 6).map((card, idx) => (
            <div
              key={idx}
              className={`rounded-md border ${theme.cardBgClass} ${compact ? 'p-1.5' : 'p-4'}`}
            >
              <div
                className={`font-bold tabular-nums ${compact ? 'text-[10px]' : 'text-2xl sm:text-3xl'}`}
                style={{ color: theme.accentHex }}
              >
                {card.val}
              </div>
              <div className={`${theme.bodyClass} ${compact ? 'text-[8px] truncate' : 'text-xs sm:text-sm mt-1'}`}>
                {card.label}
              </div>
            </div>
          ))}
        </div>
      );
    }

    if (layout === 'timeline') {
      const steps = lines.slice(0, 5).map((line, i) => {
        const [stage, desc] = line.includes('|')
          ? line.split('|').map((s) => s.trim())
          : [`Этап ${i + 1}`, line.replace(/^[•\-*]\s*/, '')];
        return { stage, desc: desc || '' };
      });
      return (
        <div className={`grid grid-cols-1 sm:grid-cols-4 ${compact ? 'gap-1 mt-1.5' : 'gap-3 mt-6'}`}>
          {steps.map((st, idx) => (
            <div key={idx} className={`relative rounded-md border ${theme.cardBgClass} ${compact ? 'p-1' : 'p-3.5'}`}>
              <div className="flex items-center gap-2">
                <span
                  className={`inline-flex shrink-0 items-center justify-center rounded-full font-bold text-white tabular-nums ${
                    compact ? 'h-3.5 w-3.5 text-[7px]' : 'h-6 w-6 text-xs'
                  }`}
                  style={{ backgroundColor: theme.accentHex }}
                >
                  {idx + 1}
                </span>
                <span className={`font-bold truncate ${theme.titleClass} ${compact ? 'text-[8px]' : 'text-sm'}`}>
                  {st.stage}
                </span>
              </div>
              <p className={`${theme.bodyClass} ${compact ? 'text-[7px] truncate mt-0.5' : 'text-xs leading-relaxed mt-2'}`}>
                {st.desc}
              </p>
            </div>
          ))}
        </div>
      );
    }

    if (layout === 'table') {
      const rowsParsed = lines.slice(0, 8).map((line) =>
        line.split('|').map((c) => c.trim())
      );
      if (rowsParsed.length === 0) return null;
      return (
        <div className={`${compact ? 'mt-1.5' : 'mt-5'} overflow-x-auto`}>
          <table className={`w-full border-collapse ${compact ? 'text-[7px]' : 'text-xs sm:text-sm'}`}>
            <tbody>
              {rowsParsed.map((cells, rIdx) => (
                <tr key={rIdx}>
                  {cells.map((cell, cIdx) =>
                    rIdx === 0 ? (
                      <th
                        key={cIdx}
                        style={{ backgroundColor: theme.accentHex }}
                        className={`border border-white/25 text-left font-bold text-white ${
                          compact ? 'px-1 py-0.5 truncate max-w-[40px]' : 'px-3 py-2'
                        }`}
                      >
                        {cell || '—'}
                      </th>
                    ) : (
                      <td
                        key={cIdx}
                        className={`border ${theme.borderClass} ${theme.cardBgClass} ${theme.bodyClass} ${
                          compact ? 'px-1 py-0.5 truncate max-w-[40px]' : 'px-3 py-2'
                        }`}
                      >
                        {cell || '—'}
                      </td>
                    )
                  )}
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      );
    }

    if (layout === 'chart') {
      const bars = lines.slice(0, 6).map((line, i) => {
        const [label, rawNum] = line.includes('|')
          ? line.split('|').map((s) => s.trim())
          : [`Показатель ${i + 1}`, line.replace(/[^\d.,-]/g, '')];
        const num = Number((rawNum || '0').replace(/\s+/g, '').replace(',', '.'));
        return { label: label || `Пункт ${i + 1}`, value: Number.isFinite(num) ? num : 0 };
      });
      const maxVal = Math.max(1, ...bars.map((b) => Math.abs(b.value)));
      return (
        <div className={`${compact ? 'mt-1.5 space-y-1' : 'mt-5 space-y-3'}`}>
          {bars.map((b, idx) => {
            const pct = Math.max(6, Math.round((Math.abs(b.value) / maxVal) * 100));
            return (
              <div key={idx} className="space-y-1">
                <div className={`flex items-center justify-between ${compact ? 'text-[7px]' : 'text-xs font-medium'}`}>
                  <span className={theme.titleClass}>{b.label}</span>
                  <span className="font-mono font-bold tabular-nums" style={{ color: theme.accentHex }}>
                    {b.value.toLocaleString('ru-RU')}
                  </span>
                </div>
                <div className={`w-full rounded-sm bg-black/10 overflow-hidden ${compact ? 'h-1.5' : 'h-4'}`}>
                  <div
                    className="h-full rounded-sm transition-all"
                    style={{ width: `${pct}%`, backgroundColor: theme.accentHex }}
                  />
                </div>
              </div>
            );
          })}
        </div>
      );
    }

    if (layout === 'two-col') {
      const mid = Math.ceil(lines.length / 2);
      const leftCol = lines.slice(0, mid);
      const rightCol = lines.slice(mid);
      return (
        <div className={`grid grid-cols-1 sm:grid-cols-2 ${compact ? 'gap-1.5 mt-1.5' : 'gap-4 mt-4'}`}>
          <div className={`rounded-md border ${theme.cardBgClass} ${compact ? 'p-1.5 space-y-0.5' : 'p-4 space-y-2'}`}>
            {leftCol.map((line, i) => (
              <p key={i} className={`${theme.bodyClass} ${compact ? 'text-[8px] truncate' : 'text-sm leading-relaxed'}`}>
                {line}
              </p>
            ))}
          </div>
          <div className={`rounded-md border ${theme.cardBgClass} ${compact ? 'p-1.5 space-y-0.5' : 'p-4 space-y-2'}`}>
            {rightCol.map((line, i) => (
              <p key={i} className={`${theme.bodyClass} ${compact ? 'text-[8px] truncate' : 'text-sm leading-relaxed'}`}>
                {line}
              </p>
            ))}
          </div>
        </div>
      );
    }

    return (
      <div className={`${slide.imageDataUrl && !compact ? 'grid grid-cols-1 md:grid-cols-5 gap-5 items-start mt-4' : compact ? 'mt-1.5 space-y-0.5' : 'mt-4 space-y-2'}`}>
        <div className={slide.imageDataUrl && !compact ? 'md:col-span-3 space-y-2' : 'space-y-1.5'}>
          {lines.map((line, i) => (
            <p
              key={i}
              className={`${theme.bodyClass} ${
                compact ? 'text-[8px] truncate' : 'text-sm sm:text-base leading-relaxed'
              }`}
            >
              {line}
            </p>
          ))}
        </div>
        {slide.imageDataUrl && !compact && (
          <div className="md:col-span-2 relative group">
            <img
              src={slide.imageDataUrl}
              alt="Иллюстрация слайда"
              className="w-full max-h-56 object-contain rounded border border-black/10 bg-black/5"
            />
            {!presenting && (
              <button
                type="button"
                onClick={() => updateActiveSlide({ imageDataUrl: undefined })}
                aria-label="Удалить изображение"
                className="absolute top-1.5 right-1.5 rounded bg-black/70 p-1 text-white opacity-90 hover:bg-black"
              >
                <X className="h-3.5 w-3.5" />
              </button>
            )}
          </div>
        )}
      </div>
    );
  };

  const transitionAnimClass =
    activeSlide?.transition === 'fade'
      ? 'animate-[fadeIn_280ms_ease-out]'
      : activeSlide?.transition === 'zoom'
        ? 'animate-[zoomIn_260ms_ease-out]'
        : activeSlide?.transition === 'slide'
          ? 'animate-[slideIn_260ms_ease-out]'
          : '';

  return (
    <div className="omni-dark-surface flex flex-1 flex-col bg-[#F3F4F6] dark:bg-[#0F172A] text-[#1E2430] dark:text-[#F1F5F9] min-w-0">
      {/* Hidden file inputs */}
      <input
        ref={importPptxInputRef}
        type="file"
        accept=".pptx"
        className="hidden"
        onChange={(e) => {
          const f = e.target.files?.[0];
          if (f) void handleImportPptx(f);
          e.target.value = '';
        }}
      />
      <input
        ref={importJsonInputRef}
        type="file"
        accept=".json,application/json"
        className="hidden"
        onChange={(e) => {
          const f = e.target.files?.[0];
          if (f) void handleImportJsonDeck(f);
          e.target.value = '';
        }}
      />
      <input
        ref={insertImageInputRef}
        type="file"
        accept="image/*"
        className="hidden"
        onChange={(e) => {
          const f = e.target.files?.[0];
          if (f) handleInsertImage(f);
          e.target.value = '';
        }}
      />

      {/* PowerPoint Ribbon Tabs */}
      <div className="no-print border-b border-[#D8DDE6] bg-white">
        <div className="flex flex-wrap items-center justify-between gap-2 px-3 pt-1.5 border-b border-[#E5E7EB]">
          <div className="flex items-center gap-1 overflow-x-auto">
            {(['Файл', 'Главная', 'Вставка', 'Дизайн и Переходы', 'Показ слайдов'] as SlidesRibbonTab[]).map(
              (tab) => (
                <button
                  key={tab}
                  type="button"
                  onClick={() => setRibbonTab(tab)}
                  className={`px-3 py-1.5 text-xs font-medium whitespace-nowrap border-b-2 transition-colors ${
                    ribbonTab === tab
                      ? 'border-[#C43E1C] text-[#C43E1C] font-semibold'
                      : 'border-transparent text-[#475569] hover:text-[#1E2430]'
                  }`}
                >
                  {tab}
                </button>
              )
            )}
          </div>

          <div className="flex items-center gap-2 pb-1">
            <input
              type="text"
              value={docTitle}
              onChange={(e) => setDocTitle(e.target.value)}
              aria-label="Название презентации"
              className="w-44 sm:w-56 rounded border border-[#D8DDE6] bg-[#F8FAFC] px-2 py-1 text-xs font-medium text-[#1E2430] focus:border-[#C43E1C] focus:bg-white focus:outline-none"
            />
            <button
              type="button"
              onClick={() => setPresenting(true)}
              className="inline-flex items-center gap-1.5 rounded bg-[#C43E1C] px-2.5 py-1 text-xs font-semibold text-white hover:bg-[#A33315] whitespace-nowrap"
            >
              <Play className="h-3.5 w-3.5" aria-hidden="true" />
              <span>Показ</span>
            </button>
          </div>
        </div>

        {/* Ribbon Command Strip */}
        <div className="flex flex-wrap items-center gap-1.5 px-3 py-2 bg-[#FAFBFD] text-xs">
          {ribbonTab === 'Файл' && (
            <>
              <button
                type="button"
                onClick={() => importPptxInputRef.current?.click()}
                className="inline-flex items-center gap-1.5 rounded border border-[#D8DDE6] bg-white px-2.5 py-1.5 font-medium hover:bg-[#F1F5F9]"
              >
                <Upload className="h-3.5 w-3.5 text-[#C43E1C]" />
                <span>Открыть .pptx</span>
              </button>
              <button
                type="button"
                onClick={() => void handleExportPptx()}
                className="inline-flex items-center gap-1.5 rounded bg-[#C43E1C] px-2.5 py-1.5 font-semibold text-white hover:bg-[#A33315]"
              >
                <Download className="h-3.5 w-3.5" />
                <span>Сохранить .pptx</span>
              </button>
              <button
                type="button"
                onClick={() => void handleExportSlidesPdf()}
                className="inline-flex items-center gap-1.5 rounded border border-[#C43E1C]/40 bg-[#FFF7ED] px-2.5 py-1.5 font-semibold text-[#C43E1C] hover:bg-[#FFEDD5]"
              >
                <FileText className="h-3.5 w-3.5" />
                <span>Скачать .pdf (16:9)</span>
              </button>
              <button
                type="button"
                onClick={() => void handleExportSlidePng()}
                className="inline-flex items-center gap-1.5 rounded border border-[#C43E1C]/40 bg-white px-2.5 py-1.5 font-semibold text-[#C43E1C] hover:bg-[#FFF7ED]"
                title="Скачать текущий слайд как HD-изображение PNG 2× (html-to-image)"
              >
                <Camera className="h-3.5 w-3.5" />
                <span>Снимок слайда .png (HD)</span>
              </button>
              <button
                type="button"
                onClick={handleExportHandout}
                className="inline-flex items-center gap-1.5 rounded border border-[#D8DDE6] bg-white px-2.5 py-1.5 font-medium hover:bg-[#F1F5F9]"
              >
                <FileCode2 className="h-3.5 w-3.5 text-[#475569]" />
                <span>Раздатка HTML</span>
              </button>
              <button
                type="button"
                onClick={handleExportStandaloneSlideshow}
                className="inline-flex items-center gap-1.5 rounded border border-[#D8DDE6] bg-white px-2.5 py-1.5 font-medium text-[#C43E1C] hover:bg-[#FFF7ED]"
              >
                <Presentation className="h-3.5 w-3.5" />
                <span>Автономный показ (.html)</span>
              </button>
              <button
                type="button"
                onClick={handleExportSpeakerScript}
                className="inline-flex items-center gap-1.5 rounded border border-[#D8DDE6] bg-white px-2.5 py-1.5 font-medium hover:bg-[#F1F5F9]"
              >
                <FileText className="h-3.5 w-3.5 text-[#475569]" />
                <span>Сценарий (.txt)</span>
              </button>
              <button
                type="button"
                onClick={() => void handleCopySlideMarkdown()}
                className="inline-flex items-center gap-1.5 rounded border border-[#D8DDE6] bg-white px-2.5 py-1.5 font-medium hover:bg-[#F1F5F9]"
              >
                <ClipboardCopy className="h-3.5 w-3.5 text-[#C43E1C]" />
                <span>Копировать MD</span>
              </button>
              <button
                type="button"
                onClick={() => importJsonInputRef.current?.click()}
                className="inline-flex items-center gap-1.5 rounded border border-[#D8DDE6] bg-white px-2.5 py-1.5 font-medium hover:bg-[#F1F5F9]"
              >
                <FileJson className="h-3.5 w-3.5 text-[#C43E1C]" />
                <span>Импорт JSON</span>
              </button>
            </>
          )}

          {ribbonTab === 'Главная' && (
            <>
              <button
                type="button"
                onClick={() => addSlide('bullets')}
                className="inline-flex items-center gap-1 rounded bg-[#C43E1C] px-2.5 py-1.5 font-semibold text-white hover:bg-[#A33315]"
              >
                <Plus className="h-3.5 w-3.5" />
                <span>Новый слайд</span>
              </button>
              <button
                type="button"
                onClick={() => duplicateSlide()}
                className="inline-flex items-center gap-1 rounded border border-[#D8DDE6] bg-white px-2 py-1.5 hover:bg-[#F1F5F9]"
                title="Дублировать слайд"
              >
                <Copy className="h-3.5 w-3.5" />
                <span>Дубль</span>
              </button>
              <button
                type="button"
                onClick={() => deleteSlide()}
                className="inline-flex items-center gap-1 rounded border border-[#D8DDE6] bg-white px-2 py-1.5 text-[#B91C1C] hover:bg-[#FEF2F2]"
                title="Удалить текущий слайд"
              >
                <Trash2 className="h-3.5 w-3.5" />
                <span>Удалить</span>
              </button>

              <span className="mx-1 h-5 w-px bg-[#D8DDE6]" />

              <span className="text-[11px] font-medium text-[#64748B]">Макет:</span>
              {(
                [
                  { id: 'title', label: 'Титульный', icon: LayoutTemplate },
                  { id: 'bullets', label: 'Тезисы', icon: List },
                  { id: 'two-col', label: '2 колонки', icon: Columns2 },
                  { id: 'metrics', label: 'KPI', icon: Grid2x2 },
                  { id: 'timeline', label: 'Таймлайн', icon: GitCommitHorizontal },
                  { id: 'chart', label: 'Диаграмма', icon: BarChart3 },
                  { id: 'table', label: 'Таблица', icon: TableIcon },
                ] as const
              ).map(({ id, label, icon: Icon }) => (
                <button
                  key={id}
                  type="button"
                  onClick={() => updateActiveSlide({ layout: id })}
                  className={`inline-flex items-center gap-1 rounded border px-2 py-1.5 font-medium ${
                    (activeSlide?.layout || 'bullets') === id
                      ? 'border-[#C43E1C] bg-[#FFF7ED] text-[#C43E1C]'
                      : 'border-[#D8DDE6] bg-white hover:bg-[#F1F5F9]'
                  }`}
                >
                  <Icon className="h-3.5 w-3.5" />
                  <span>{label}</span>
                </button>
              ))}

              <span className="mx-1 h-5 w-px bg-[#D8DDE6]" />

              <button
                type="button"
                onClick={() => setSorterOpen((v) => !v)}
                className={`inline-flex items-center gap-1 rounded border px-2.5 py-1.5 font-medium ${
                  sorterOpen
                    ? 'border-[#C43E1C] bg-[#FFF7ED] text-[#C43E1C]'
                    : 'border-[#D8DDE6] bg-white hover:bg-[#F1F5F9]'
                }`}
              >
                <LayoutGrid className="h-3.5 w-3.5" />
                <span>Сортировщик слайдов</span>
              </button>
              <button
                type="button"
                onClick={() => setNotesOpen((v) => !v)}
                className={`inline-flex items-center gap-1 rounded border px-2 py-1.5 font-medium ${
                  notesOpen
                    ? 'border-[#C43E1C] bg-[#FFF7ED] text-[#C43E1C]'
                    : 'border-[#D8DDE6] bg-white hover:bg-[#F1F5F9]'
                }`}
              >
                <MessageSquareText className="h-3.5 w-3.5" />
                <span>Заметки</span>
              </button>
            </>
          )}

          {ribbonTab === 'Вставка' && (
            <>
              <button
                type="button"
                onClick={() => insertImageInputRef.current?.click()}
                className="inline-flex items-center gap-1.5 rounded border border-[#D8DDE6] bg-white px-2.5 py-1.5 font-medium hover:bg-[#F1F5F9]"
              >
                <ImagePlus className="h-3.5 w-3.5 text-[#C43E1C]" />
                <span>Изображение с диска</span>
              </button>
              <span className="mx-1 h-5 w-px bg-[#D8DDE6]" />
              <span className="text-[11px] font-semibold text-[#475569]">Шаблоны слайдов:</span>
              {SLIDE_BLUEPRINTS.map((bp) => (
                <button
                  key={bp.id}
                  type="button"
                  onClick={() => insertBlueprintSlide(bp)}
                  className="inline-flex items-center gap-1 rounded border border-[#D8DDE6] bg-white px-2 py-1 text-[11px] font-medium hover:border-[#C43E1C] hover:bg-[#FFF7ED]"
                >
                  <Plus className="h-3 w-3 text-[#C43E1C]" />
                  <span>{bp.label}</span>
                </button>
              ))}
              {activeSlide?.imageDataUrl && (
                <button
                  type="button"
                  onClick={() => updateActiveSlide({ imageDataUrl: undefined })}
                  className="inline-flex items-center gap-1 rounded border border-[#FECACA] bg-[#FEF2F2] px-2.5 py-1.5 text-[#B91C1C]"
                >
                  <Trash2 className="h-3.5 w-3.5" />
                  <span>Убрать фото</span>
                </button>
              )}
              <button
                type="button"
                onClick={() => {
                  setSlideEqDraft(activeSlide?.equationLatex || 'E = mc^2');
                  setShowSlideEqBar((v) => !v);
                }}
                aria-pressed={showSlideEqBar}
                className={`inline-flex items-center gap-1.5 rounded border px-2.5 py-1.5 font-medium ${
                  showSlideEqBar
                    ? 'border-[#C43E1C] bg-[#FFF7ED] text-[#C43E1C]'
                    : 'border-[#D8DDE6] bg-white hover:bg-[#F1F5F9]'
                }`}
              >
                <Sigma className="h-3.5 w-3.5 text-[#C43E1C]" />
                <span>Формула KaTeX</span>
              </button>
              <button
                type="button"
                onClick={() => {
                  setShowSlideSmartArt((v) => !v);
                  setShowSlideQr(false);
                }}
                aria-pressed={showSlideSmartArt}
                className={`inline-flex items-center gap-1.5 rounded border px-2.5 py-1.5 font-medium ${
                  showSlideSmartArt
                    ? 'border-[#C43E1C] bg-[#FFF7ED] text-[#C43E1C]'
                    : 'border-[#D8DDE6] bg-white hover:bg-[#F1F5F9]'
                }`}
              >
                <Network className="h-3.5 w-3.5 text-[#C43E1C]" />
                <span>SmartArt (Mermaid)</span>
              </button>
              <button
                type="button"
                onClick={() => {
                  setShowSlideQr((v) => !v);
                  setShowSlideSmartArt(false);
                  setShowSlideBarcode(false);
                }}
                aria-pressed={showSlideQr}
                className={`inline-flex items-center gap-1.5 rounded border px-2.5 py-1.5 font-medium ${
                  showSlideQr
                    ? 'border-[#C43E1C] bg-[#FFF7ED] text-[#C43E1C]'
                    : 'border-[#D8DDE6] bg-white hover:bg-[#F1F5F9]'
                }`}
              >
                <QrCode className="h-3.5 w-3.5 text-[#C43E1C]" />
                <span>QR-код</span>
              </button>
              <button
                type="button"
                onClick={() => {
                  setShowSlideBarcode((v) => !v);
                  setShowSlideQr(false);
                  setShowSlideSmartArt(false);
                }}
                aria-pressed={showSlideBarcode}
                className={`inline-flex items-center gap-1.5 rounded border px-2.5 py-1.5 font-medium ${
                  showSlideBarcode
                    ? 'border-[#C43E1C] bg-[#FFF7ED] text-[#C43E1C]'
                    : 'border-[#D8DDE6] bg-white hover:bg-[#F1F5F9]'
                }`}
              >
                <Barcode className="h-3.5 w-3.5 text-[#C43E1C]" />
                <span>Штрихкод</span>
              </button>
              <button
                type="button"
                onClick={() => setShowKonvaModal(true)}
                className="inline-flex items-center gap-1.5 rounded border border-[#464775] bg-[#F5F5FA] px-2.5 py-1.5 font-semibold text-[#464775] hover:bg-[#E8E8F4]"
                title="Свободный векторный холст Konva: фигуры, поворот, анимации, экспорт PNG 2×"
              >
                <PenTool className="h-3.5 w-3.5" />
                <span>Холст Konva</span>
              </button>
              {onAskAiForDeck && (
                <button
                  type="button"
                  onClick={() =>
                    onAskAiForDeck(
                      `Создай полноценную презентацию из 4 слайдов по теме «${docTitle}». Верни СТРОГО JSON-массив объектов [{"title":"...","subtitle":"...","body":"...","layout":"title|bullets|metrics|timeline|chart|table|two-col","notes":"..."}]. Для layout "metrics" и "timeline" используй формат строк "Значение | Описание", для "chart" — "Категория | Число", для "table" — "Кол1 | Кол2 | Кол3".`
                    )
                  }
                  className="inline-flex items-center gap-1.5 rounded bg-[#C43E1C] px-2.5 py-1.5 font-semibold text-white hover:bg-[#A63315]"
                >
                  <Sparkles className="h-3.5 w-3.5" />
                  <span>Сгенерировать 4 слайда ИИ</span>
                </button>
              )}
            </>
          )}

          {ribbonTab === 'Дизайн и Переходы' && (
            <>
              <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-[#475569]">
                <Palette className="h-3.5 w-3.5 text-[#C43E1C]" /> Тема:
              </span>
              {SLIDE_THEMES.map((t) => (
                <button
                  key={t.id}
                  type="button"
                  onClick={() => {
                    setThemeId(t.id);
                    setCustomAccent('');
                  }}
                  className={`inline-flex items-center gap-1.5 rounded border px-2 py-1 text-[11px] font-medium ${
                    themeId === t.id
                      ? 'border-[#C43E1C] bg-[#FFF7ED] text-[#C43E1C]'
                      : 'border-[#D8DDE6] bg-white hover:bg-[#F1F5F9]'
                  }`}
                >
                  <span
                    className="h-3 w-3 rounded-sm border border-black/20"
                    style={{ backgroundColor: t.swatchBg }}
                  />
                  <span>{t.name}</span>
                </button>
              ))}

              <span className="mx-1 h-5 w-px bg-[#D8DDE6]" />

              <span className="text-[11px] font-semibold text-[#475569]">Акцент:</span>
              {ACCENT_PRESETS.map((hex) => (
                <button
                  key={hex}
                  type="button"
                  onClick={() => setCustomAccent(hex)}
                  aria-label={`Цвет акцента ${hex}`}
                  className={`h-4 w-4 rounded-full border ${
                    theme.accentHex === hex ? 'ring-2 ring-offset-1 ring-[#1E2430]' : 'border-black/20'
                  }`}
                  style={{ backgroundColor: hex }}
                />
              ))}

              {(() => {
                const bgHex = theme.bgClass.includes('bg-[#0') || theme.bgClass.includes('bg-[#1') ? '#0F172A' : '#FFFFFF';
                const audit = analyzeSlideContrastAndPalette(theme.accentHex, bgHex);
                return (
                  <span
                    className={`ml-1 inline-flex items-center gap-1.5 rounded border px-2 py-0.5 text-[10px] font-semibold ${
                      audit.level === 'AAA'
                        ? 'border-[#BBF7D0] bg-[#F0FDF4] text-[#166534]'
                        : audit.level === 'AA'
                          ? 'border-[#BFDBFE] bg-[#EFF6FF] text-[#185ABD]'
                          : 'border-[#FECACA] bg-[#FEF2F2] text-[#B91C1C]'
                    }`}
                    title={`Проверка контрастности Chroma.js: ${audit.label}`}
                  >
                    <span>WCAG {audit.level} ({audit.ratio}:1)</span>
                    <span className="inline-flex items-center gap-0.5">
                      {audit.palette.map((c) => (
                        <button
                          key={c}
                          type="button"
                          onClick={() => setCustomAccent(c)}
                          aria-label={`Гармоничный акцент ${c}`}
                          className="h-2.5 w-2.5 rounded-full border border-black/20"
                          style={{ backgroundColor: c }}
                        />
                      ))}
                    </span>
                  </span>
                );
              })()}

              <span className="mx-1 h-5 w-px bg-[#D8DDE6]" />

              <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-[#475569]">
                <Ratio className="h-3.5 w-3.5" /> Формат:
              </span>
              {(['16:9', '4:3'] as const).map((r) => (
                <button
                  key={r}
                  type="button"
                  onClick={() => setAspectRatio(r)}
                  className={`rounded border px-2 py-1 text-[11px] font-mono font-medium ${
                    aspectRatio === r
                      ? 'border-[#C43E1C] bg-[#FFF7ED] text-[#C43E1C]'
                      : 'border-[#D8DDE6] bg-white hover:bg-[#F1F5F9]'
                  }`}
                >
                  {r}
                </button>
              ))}

              <span className="mx-1 h-5 w-px bg-[#D8DDE6]" />

              <span className="text-[11px] font-semibold text-[#475569]">Шрифт:</span>
              {(
                [
                  { id: 'sans', label: 'Интер' },
                  { id: 'serif', label: 'Классика' },
                  { id: 'mono', label: 'Техно' },
                ] as const
              ).map((f) => (
                <button
                  key={f.id}
                  type="button"
                  onClick={() => setDeckFont(f.id)}
                  className={`rounded border px-2 py-1 text-[11px] font-medium ${
                    deckFont === f.id
                      ? 'border-[#C43E1C] bg-[#FFF7ED] text-[#C43E1C]'
                      : 'border-[#D8DDE6] bg-white hover:bg-[#F1F5F9]'
                  }`}
                >
                  {f.label}
                </button>
              ))}

              <span className="mx-1 h-5 w-px bg-[#D8DDE6]" />

              <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-[#475569]">
                <Sparkles className="h-3.5 w-3.5 text-[#C43E1C]" /> Переход:
              </span>
              {(
                [
                  { id: 'none', label: 'Нет' },
                  { id: 'fade', label: 'Плавный' },
                  { id: 'slide', label: 'Сдвиг' },
                  { id: 'zoom', label: 'Масштаб' },
                ] as const
              ).map((tr) => (
                <button
                  key={tr.id}
                  type="button"
                  onClick={() => updateActiveSlide({ transition: tr.id })}
                  className={`rounded border px-2 py-1 text-[11px] font-medium ${
                    (activeSlide?.transition || 'fade') === tr.id
                      ? 'border-[#C43E1C] bg-[#FFF7ED] text-[#C43E1C]'
                      : 'border-[#D8DDE6] bg-white hover:bg-[#F1F5F9]'
                  }`}
                >
                  {tr.label}
                </button>
              ))}
              <button
                type="button"
                onClick={() => applyTransitionToAll(activeSlide?.transition || 'fade')}
                className="rounded border border-[#D8DDE6] bg-white px-2 py-1 text-[11px] font-medium text-[#185ABD] hover:bg-[#EFF6FF]"
              >
                Ко всем
              </button>

              <span className="mx-1 h-5 w-px bg-[#D8DDE6]" />

              <input
                type="text"
                value={masterLogo}
                onChange={(e) => setMasterLogo(e.target.value)}
                placeholder="Бренд (Образец)..."
                aria-label="Бренд образца слайдов"
                className="w-28 rounded border border-[#D8DDE6] bg-white px-2 py-1 text-[11px] font-semibold text-[#1E2430] focus:border-[#C43E1C] focus:outline-none"
              />
              <select
                value={activeSlide?.bgGradient || 'none'}
                onChange={(e) =>
                  updateActiveSlide({
                    bgGradient: e.target.value as SlideDocumentItem['bgGradient'],
                  })
                }
                aria-label="Градиент фона слайда"
                className="rounded border border-[#D8DDE6] bg-white px-2 py-1 text-[11px] text-[#1E2430]"
              >
                <option value="none">Фон: Тема</option>
                <option value="ocean">Градиент: Океан</option>
                <option value="sunset">Градиент: Закат</option>
                <option value="graphite">Градиент: Графит</option>
                <option value="emerald">Градиент: Изумруд</option>
              </select>
              <input
                type="text"
                value={slideFooter}
                onChange={(e) => setSlideFooter(e.target.value)}
                placeholder="Колонтитул слайдов..."
                aria-label="Колонтитул слайдов"
                className="w-36 rounded border border-[#D8DDE6] bg-white px-2 py-1 text-[11px] text-[#1E2430] focus:border-[#C43E1C] focus:outline-none"
              />
              <button
                type="button"
                onClick={() => setShowSlideNumbers((v) => !v)}
                className={`rounded border px-2 py-1 text-[11px] font-medium ${
                  showSlideNumbers
                    ? 'border-[#C43E1C] bg-[#FFF7ED] text-[#C43E1C]'
                    : 'border-[#D8DDE6] bg-white hover:bg-[#F1F5F9]'
                }`}
              >
                Номера #
              </button>
              <button
                type="button"
                onClick={() => setShowGuides((v) => !v)}
                aria-pressed={showGuides}
                className={`inline-flex items-center gap-1 rounded border px-2 py-1 text-[11px] font-medium ${
                  showGuides
                    ? 'border-[#C43E1C] bg-[#FFF7ED] text-[#C43E1C]'
                    : 'border-[#D8DDE6] bg-white hover:bg-[#F1F5F9]'
                }`}
              >
                <Grid2x2 className="h-3.5 w-3.5" />
                <span>Сетка 3×3</span>
              </button>
            </>
          )}

          {ribbonTab === 'Показ слайдов' && (
            <>
              <button
                type="button"
                onClick={() => {
                  setActiveIndex(0);
                  setPresenting(true);
                }}
                className="inline-flex items-center gap-1.5 rounded bg-[#C43E1C] px-3 py-1.5 font-semibold text-white hover:bg-[#A33315]"
              >
                <Presentation className="h-3.5 w-3.5" />
                <span>С первого слайда</span>
              </button>
              <button
                type="button"
                onClick={() => setPresenting(true)}
                className="inline-flex items-center gap-1.5 rounded border border-[#D8DDE6] bg-white px-2.5 py-1.5 font-medium hover:bg-[#F1F5F9]"
              >
                <Play className="h-3.5 w-3.5 text-[#C43E1C]" />
                <span>С текущего слайда ({safeIndex + 1})</span>
              </button>
              <button
                type="button"
                onClick={() => {
                  setAutoPlay(true);
                  setPresenting(true);
                }}
                className="inline-flex items-center gap-1.5 rounded border border-[#D8DDE6] bg-white px-2.5 py-1.5 font-medium hover:bg-[#F1F5F9]"
              >
                <Sparkles className="h-3.5 w-3.5 text-[#107C41]" />
                <span>Автопоказ (5 сек)</span>
              </button>
              <span className="mx-1 h-5 w-px bg-[#D8DDE6]" />
              <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-[#475569]">
                <Clock className="h-3.5 w-3.5 text-[#C43E1C]" /> Темп (сек/слайд):
              </span>
              {[15, 30, 45, 60, 90].map((sec) => (
                <button
                  key={sec}
                  type="button"
                  onClick={() => setSecPerSlide(sec)}
                  className={`rounded border px-2 py-1 font-mono text-[11px] ${
                    secPerSlide === sec
                      ? 'border-[#C43E1C] bg-[#FFF7ED] text-[#C43E1C] font-semibold'
                      : 'border-[#D8DDE6] bg-white hover:bg-[#F1F5F9]'
                  }`}
                >
                  {sec}с
                </button>
              ))}
              <span className="font-mono text-[11px] tabular-nums text-[#475569]">
                План: ~{formatTimer(totalEstimatedSec)}
              </span>
              <span className="mx-1 h-5 w-px bg-[#D8DDE6]" />
              <button
                type="button"
                onClick={() => {
                  const nextHidden = !activeSlide?.hidden;
                  updateActiveSlide({ hidden: nextHidden });
                  onNotify(
                    nextHidden
                      ? `Слайд ${safeIndex + 1} скрыт (будет пропущен при показе).`
                      : `Слайд ${safeIndex + 1} снова участвует в показе.`
                  );
                }}
                aria-pressed={Boolean(activeSlide?.hidden)}
                className={`inline-flex items-center gap-1 rounded border px-2.5 py-1 text-[11px] font-medium ${
                  activeSlide?.hidden
                    ? 'border-[#F59E0B] bg-[#FFFBEB] text-[#B45309] font-semibold'
                    : 'border-[#D8DDE6] bg-white text-[#334155] hover:bg-[#F1F5F9]'
                }`}
              >
                {activeSlide?.hidden ? <EyeOff className="h-3.5 w-3.5" /> : <Eye className="h-3.5 w-3.5" />}
                <span>{activeSlide?.hidden ? 'Слайд скрыт' : 'Скрыть слайд'}</span>
              </button>
              <span className="mx-1 h-5 w-px bg-[#D8DDE6]" />
              <button
                type="button"
                disabled={isSlideTtsBusy}
                onClick={() => void handleSynthesizeSlideSpeech()}
                className="inline-flex items-center gap-1.5 rounded border border-[#FED7AA] bg-[#FFF7ED] px-2.5 py-1 text-[11px] font-semibold text-[#C43E1C] hover:bg-[#FFEDD5] disabled:opacity-60"
                title="Нейронная озвучка заметок докладчика через Gemini TTS"
              >
                <Volume2 className="h-3.5 w-3.5" />
                <span>{isSlideTtsBusy ? 'Синтез речи...' : 'Озвучить речь (Gemini TTS)'}</span>
              </button>
            </>
          )}
        </div>

        {/* Inline Slide KaTeX Formula Editor */}
        {showSlideEqBar && (
          <div className="flex flex-wrap items-center gap-2 border-t border-[#E5E7EB] bg-[#FFF7ED]/70 px-3 py-2 text-xs">
            <span className="font-semibold text-[#C43E1C]">Формула KaTeX на слайде:</span>
            <input
              type="text"
              value={slideEqDraft}
              onChange={(e) => setSlideEqDraft(e.target.value)}
              placeholder="Напр. \text{ROI} = \frac{\text{Прибыль}}{\text{Затраты}} \times 100\%"
              className="min-w-[220px] flex-1 rounded border border-[#D8DDE6] bg-white px-2 py-1 font-mono text-xs"
            />
            <div className="rounded border border-[#FED7AA] bg-white px-2.5 py-0.5 text-sm">
              <KatexFormula latex={slideEqDraft} />
            </div>
            <button
              type="button"
              onClick={() => {
                updateActiveSlide({ equationLatex: slideEqDraft.trim() || undefined });
                setShowSlideEqBar(false);
                onNotify('Формула KaTeX добавлена на слайд.');
              }}
              className="rounded bg-[#C43E1C] px-2.5 py-1 font-semibold text-white hover:bg-[#A33315]"
            >
              Применить
            </button>
            {activeSlide?.equationLatex && (
              <button
                type="button"
                onClick={() => {
                  updateActiveSlide({ equationLatex: undefined });
                  setShowSlideEqBar(false);
                }}
                className="rounded border border-[#FECACA] bg-white px-2 py-1 text-[#B91C1C]"
              >
                Убрать
              </button>
            )}
          </div>
        )}

        {/* Inline SmartArt (Mermaid) Builder for Slides */}
        {showSlideSmartArt && (
          <div className="border-t border-[#E5E7EB] bg-[#FFF7ED]/70 px-3 py-2.5 text-xs space-y-2">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="flex flex-wrap items-center gap-1">
                <span className="font-semibold text-[#C43E1C] mr-1">SmartArt (Mermaid):</span>
                {MERMAID_SMARTART_PRESETS.map((preset) => (
                  <button
                    key={preset.id}
                    type="button"
                    onClick={() => setSlideMermaidCode(preset.code)}
                    className="rounded border border-[#FED7AA] bg-white px-2 py-0.5 text-[11px] font-medium text-[#7C2D12] hover:bg-[#FFEDD5]"
                  >
                    {preset.label}
                  </button>
                ))}
              </div>
              <div className="flex items-center gap-1.5">
                <button
                  type="button"
                  onClick={() => void handleInsertSmartArtOnSlide()}
                  className="rounded bg-[#C43E1C] px-2.5 py-1 font-semibold text-white hover:bg-[#A33315]"
                >
                  Вставить на слайд
                </button>
                <button
                  type="button"
                  onClick={() => setShowSlideSmartArt(false)}
                  className="rounded border border-[#D8DDE6] bg-white p-1 text-[#475569] hover:bg-[#F1F5F9]"
                >
                  <X className="h-3.5 w-3.5" />
                </button>
              </div>
            </div>
            <div className="grid grid-cols-1 lg:grid-cols-2 gap-2.5">
              <textarea
                rows={4}
                value={slideMermaidCode}
                onChange={(e) => setSlideMermaidCode(e.target.value)}
                className="w-full rounded border border-[#D8DDE6] bg-white p-2 font-mono text-[11px] text-[#1E2430] focus:border-[#C43E1C] focus:outline-none"
              />
              <div className="rounded border border-[#FED7AA] bg-white p-2 max-h-40 overflow-auto">
                <MermaidDiagram code={slideMermaidCode} />
              </div>
            </div>
          </div>
        )}

        {/* Inline QR Code Generator for Slides */}
        {showSlideQr && (
          <div className="flex flex-wrap items-center gap-2 border-t border-[#E5E7EB] bg-[#FFF7ED]/70 px-3 py-2 text-xs">
            <span className="font-semibold text-[#C43E1C]">QR-код на слайд:</span>
            <input
              type="text"
              value={slideQrText}
              onChange={(e) => setSlideQrText(e.target.value)}
              placeholder="Ссылка, контакт или Telegram..."
              className="min-w-[220px] flex-1 rounded border border-[#D8DDE6] bg-white px-2.5 py-1 text-xs"
            />
            <button
              type="button"
              onClick={() => void handleInsertQrOnSlide()}
              className="rounded bg-[#C43E1C] px-3 py-1 font-semibold text-white hover:bg-[#A33315]"
            >
              Вставить QR-код
            </button>
            <button
              type="button"
              onClick={() => setShowSlideQr(false)}
              className="rounded border border-[#D8DDE6] bg-white p-1 text-[#475569]"
            >
              <X className="h-3.5 w-3.5" />
            </button>
          </div>
        )}

        {/* Inline Barcode Generator (JsBarcode) for Slides */}
        {showSlideBarcode && (
          <div className="flex flex-wrap items-center gap-2 border-t border-[#E5E7EB] bg-[#FFF7ED]/70 px-3 py-2 text-xs">
            <span className="font-semibold text-[#C43E1C]">Штрихкод (JsBarcode):</span>
            <select
              value={slideBarcodeFormat}
              onChange={(e) => setSlideBarcodeFormat(e.target.value as BarcodeFormatType)}
              className="rounded border border-[#D8DDE6] bg-white px-2 py-1 text-xs"
            >
              <option value="CODE128">CODE128</option>
              <option value="EAN13">EAN13 (12–13 цифр)</option>
              <option value="CODE39">CODE39</option>
              <option value="ITF14">ITF14 (14 цифр)</option>
            </select>
            <input
              type="text"
              value={slideBarcodeValue}
              onChange={(e) => setSlideBarcodeValue(e.target.value)}
              placeholder="Артикул, SKU или код товара..."
              className="min-w-[200px] flex-1 rounded border border-[#D8DDE6] bg-white px-2.5 py-1 font-mono text-xs"
            />
            <button
              type="button"
              onClick={handleInsertBarcodeOnSlide}
              className="rounded bg-[#C43E1C] px-3 py-1 font-semibold text-white hover:bg-[#A33315]"
            >
              Вставить на слайд
            </button>
            <button
              type="button"
              onClick={() => setShowSlideBarcode(false)}
              className="rounded border border-[#D8DDE6] bg-white p-1 text-[#475569]"
            >
              <X className="h-3.5 w-3.5" />
            </button>
          </div>
        )}

        {/* Gemini Neural TTS Audio Player Bar */}
        {slideTtsUrl && (
          <div className="flex flex-wrap items-center justify-between gap-2 border-t border-[#FED7AA] bg-[#FFF7ED] px-3 py-2 text-xs">
            <div className="flex items-center gap-2 flex-1 min-w-[240px]">
              <Volume2 className="h-4 w-4 text-[#C43E1C] shrink-0" />
              <span className="font-semibold text-[#7C2D12] whitespace-nowrap">
                Озвучка слайда №{safeIndex + 1}:
              </span>
              <audio controls src={slideTtsUrl} className="h-8 flex-1 max-w-md" />
            </div>
            <div className="flex items-center gap-1.5">
              <a
                href={slideTtsUrl}
                download={`slide_${safeIndex + 1}_speech.wav`}
                className="inline-flex items-center gap-1 rounded border border-[#FDBA74] bg-white px-2.5 py-1 text-[11px] font-medium text-[#7C2D12] hover:bg-[#FFEDD5]"
              >
                <Download className="h-3 w-3" />
                <span>Скачать .wav</span>
              </a>
              <button
                type="button"
                onClick={() => {
                  URL.revokeObjectURL(slideTtsUrl);
                  setSlideTtsUrl(null);
                }}
                aria-label="Закрыть плеер озвучки"
                className="rounded border border-[#D8DDE6] bg-white p-1 text-[#475569]"
              >
                <X className="h-3.5 w-3.5" />
              </button>
            </div>
          </div>
        )}
      </div>

      {/* Main Content Area: Slide Sorter Grid OR Editor Canvas */}
      {sorterOpen ? (
        <div className="flex-1 overflow-auto p-4 sm:p-6 pb-20 md:pb-6">
          <div className="mb-4 flex items-center justify-between">
            <h2 className="text-sm font-bold text-[#1E2430]">
              Сортировщик слайдов ({slides.length}) — нажмите на слайд для редактирования
            </h2>
            <button
              type="button"
              onClick={() => setSorterOpen(false)}
              className="rounded border border-[#D8DDE6] bg-white px-3 py-1.5 text-xs font-semibold hover:bg-[#F1F5F9]"
            >
              Вернуться к редактору
            </button>
          </div>
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 xl:grid-cols-4 gap-4">
            {slides.map((sl, idx) => (
              <div
                key={sl.id}
                className={`rounded-lg border-2 p-2 bg-white transition-all ${
                  idx === safeIndex ? 'border-[#C43E1C] shadow-md' : 'border-[#D8DDE6]'
                }`}
              >
                <button
                  type="button"
                  onClick={() => {
                    setActiveIndex(idx);
                    setSorterOpen(false);
                  }}
                  className={`block w-full aspect-video rounded border ${theme.bgClass} ${theme.borderClass} p-3 text-left overflow-hidden`}
                >
                  <div className={`text-[11px] font-bold truncate ${theme.titleClass}`}>
                    {sl.title}
                  </div>
                  <div className={`text-[9px] truncate ${theme.subtitleClass}`}>
                    {sl.subtitle}
                  </div>
                  {renderSlideBodyVisual(sl, true)}
                </button>
                <div className="mt-2 flex items-center justify-between text-[11px] text-[#64748B]">
                  <span className="font-semibold">Слайд {idx + 1}</span>
                  <div className="flex items-center gap-1">
                    <button
                      type="button"
                      onClick={() => moveSlide(idx, -1)}
                      disabled={idx === 0}
                      className="rounded p-1 hover:bg-[#F1F5F9] disabled:opacity-30"
                      aria-label="Переместить выше"
                    >
                      <ArrowUp className="h-3.5 w-3.5" />
                    </button>
                    <button
                      type="button"
                      onClick={() => moveSlide(idx, 1)}
                      disabled={idx === slides.length - 1}
                      className="rounded p-1 hover:bg-[#F1F5F9] disabled:opacity-30"
                      aria-label="Переместить ниже"
                    >
                      <ArrowDown className="h-3.5 w-3.5" />
                    </button>
                    <button
                      type="button"
                      onClick={() => duplicateSlide(idx)}
                      className="rounded p-1 hover:bg-[#F1F5F9]"
                      aria-label="Дублировать слайд"
                    >
                      <Copy className="h-3.5 w-3.5" />
                    </button>
                    <button
                      type="button"
                      onClick={() => deleteSlide(idx)}
                      className="rounded p-1 text-[#B91C1C] hover:bg-[#FEF2F2]"
                      aria-label="Удалить слайд"
                    >
                      <Trash2 className="h-3.5 w-3.5" />
                    </button>
                  </div>
                </div>
              </div>
            ))}
          </div>
        </div>
      ) : (
        <div className="flex flex-1 flex-col md:flex-row min-h-0 overflow-hidden pb-16 md:pb-0">
          {/* Left Filmstrip Thumbnails */}
          <aside className="no-print w-full md:w-56 shrink-0 border-b md:border-b-0 md:border-r border-[#D8DDE6] bg-[#EAECEF] p-2.5 overflow-x-auto md:overflow-y-auto">
            <div className="mb-2 hidden md:flex items-center gap-1.5 rounded border border-[#D8DDE6] bg-white px-2 py-1">
              <Search className="h-3 w-3 text-[#64748B] shrink-0" aria-hidden="true" />
              <input
                type="text"
                value={slideFilter}
                onChange={(e) => setSlideFilter(e.target.value)}
                placeholder="Поиск слайда..."
                aria-label="Фильтр слайдов"
                className="w-full bg-transparent text-[11px] text-[#1E2430] focus:outline-none"
              />
            </div>
            <div className="flex md:flex-col gap-2.5">
              {slides
                .map((sl, idx) => ({ sl, idx }))
                .filter(({ sl }) => {
                  const q = slideFilter.trim().toLowerCase();
                  if (!q) return true;
                  return `${sl.title} ${sl.subtitle} ${sl.body}`.toLowerCase().includes(q);
                })
                .map(({ sl, idx }) => (
                <div
                  key={sl.id}
                  onClick={() => setActiveIndex(idx)}
                  role="button"
                  tabIndex={0}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter' || e.key === ' ') {
                      e.preventDefault();
                      setActiveIndex(idx);
                    }
                  }}
                  className={`group shrink-0 w-40 md:w-full rounded border-2 p-1.5 bg-white cursor-pointer transition-colors ${
                    idx === safeIndex
                      ? 'border-[#C43E1C] shadow-sm'
                      : 'border-transparent hover:border-[#CBD5E1]'
                  } ${sl.hidden ? 'opacity-55' : ''}`}
                >
                  <div className="flex items-center justify-between mb-1 px-0.5 text-[10px] text-[#64748B]">
                    <span className="inline-flex items-center gap-1 font-semibold">
                      <span>{idx + 1}</span>
                      {sl.hidden && <EyeOff className="h-3 w-3 text-[#B45309]" aria-label="Скрытый слайд" />}
                    </span>
                    <div className="flex items-center gap-0.5 opacity-80 group-hover:opacity-100">
                      <button
                        type="button"
                        onClick={(e) => {
                          e.stopPropagation();
                          moveSlide(idx, -1);
                        }}
                        disabled={idx === 0}
                        aria-label="Вверх"
                        className="rounded p-0.5 hover:bg-[#F1F5F9] disabled:opacity-25"
                      >
                        <ArrowUp className="h-3 w-3" />
                      </button>
                      <button
                        type="button"
                        onClick={(e) => {
                          e.stopPropagation();
                          moveSlide(idx, 1);
                        }}
                        disabled={idx === slides.length - 1}
                        aria-label="Вниз"
                        className="rounded p-0.5 hover:bg-[#F1F5F9] disabled:opacity-25"
                      >
                        <ArrowDown className="h-3 w-3" />
                      </button>
                    </div>
                  </div>
                  <div
                    className={`omni-slide-card aspect-video rounded border ${theme.bgClass} ${theme.borderClass} p-2 overflow-hidden`}
                  >
                    <div className={`text-[9px] font-bold truncate ${theme.titleClass}`}>
                      {sl.title}
                    </div>
                    <div className={`text-[7px] truncate ${theme.subtitleClass}`}>
                      {sl.subtitle}
                    </div>
                    {renderSlideBodyVisual(sl, true)}
                  </div>
                </div>
              ))}
              <button
                type="button"
                onClick={() => addSlide('bullets')}
                className="shrink-0 w-32 md:w-full rounded border border-dashed border-[#94A3B8] bg-white/70 dark:border-[#475569] dark:bg-[#1E293B] py-3 text-xs font-medium text-[#475569] dark:text-[#CBD5E1] hover:border-[#C43E1C] hover:text-[#C43E1C] dark:hover:bg-[#334155] flex items-center justify-center gap-1"
              >
                <Plus className="h-3.5 w-3.5" />
                <span>Слайд</span>
              </button>
            </div>
          </aside>

          {/* Center Slide Canvas + Direct Content Editor */}
          <div className="flex-1 flex flex-col min-w-0 overflow-y-auto p-3 sm:p-5 gap-4">
            {/* Live Visual Stage (16:9 or 4:3) */}
            <div className={`mx-auto w-full ${aspectRatio === '4:3' ? 'max-w-3xl' : 'max-w-4xl'}`}>
              <div
                ref={slideStageRef}
                key={transitionKey}
                style={
                  activeSlide?.bgGradient === 'ocean'
                    ? { backgroundImage: 'linear-gradient(135deg, #EFF6FF 0%, #DBEAFE 55%, #E0F2FE 100%)' }
                    : activeSlide?.bgGradient === 'sunset'
                      ? { backgroundImage: 'linear-gradient(135deg, #FFF7ED 0%, #FFEDD5 55%, #FEE2E2 100%)' }
                      : activeSlide?.bgGradient === 'graphite'
                        ? { backgroundImage: 'linear-gradient(135deg, #0F172A 0%, #1E293B 100%)' }
                        : activeSlide?.bgGradient === 'emerald'
                          ? { backgroundImage: 'linear-gradient(135deg, #ECFDF5 0%, #D1FAE5 100%)' }
                          : undefined
                }
                className={`omni-slide-card relative ${aspectRatio === '4:3' ? 'aspect-[4/3]' : 'aspect-video'} w-full rounded-lg border ${theme.bgClass} ${theme.borderClass} ${
                  deckFont === 'serif' ? 'font-serif' : deckFont === 'mono' ? 'font-mono' : 'font-sans'
                } shadow-md p-5 sm:p-8 flex flex-col justify-between overflow-auto ${transitionAnimClass}`}
              >
                <div
                  className="absolute top-0 left-0 right-0 h-1.5 rounded-t-lg"
                  style={{ backgroundColor: theme.accentHex }}
                />

                {masterLogo.trim() && (
                  <div
                    className="pointer-events-none mb-2 flex justify-end text-[10px] sm:text-[11px] font-bold tracking-wider uppercase opacity-75"
                    style={{ color: theme.accentHex }}
                  >
                    <span>{masterLogo}</span>
                  </div>
                )}

                {showGuides && (
                  <div
                    aria-hidden="true"
                    data-testid="slides-rule-of-thirds-grid"
                    className="pointer-events-none absolute inset-0 z-20"
                  >
                    <div className="absolute top-0 bottom-0 left-1/3 border-l border-dashed border-[#C43E1C]/45" />
                    <div className="absolute top-0 bottom-0 left-2/3 border-l border-dashed border-[#C43E1C]/45" />
                    <div className="absolute left-0 right-0 top-1/3 border-t border-dashed border-[#C43E1C]/45" />
                    <div className="absolute left-0 right-0 top-2/3 border-t border-dashed border-[#C43E1C]/45" />
                  </div>
                )}

                {activeSlide && (
                  <div
                    className={`flex-1 flex flex-col ${
                      activeSlide.layout === 'title' ? 'justify-center' : 'justify-start'
                    }`}
                  >
                    <h2
                      className={`font-bold tracking-tight ${theme.titleClass} ${
                        activeSlide.layout === 'title'
                          ? 'text-xl sm:text-4xl'
                          : 'text-lg sm:text-3xl'
                      }`}
                    >
                      {activeSlide.title || 'Без заголовка'}
                    </h2>
                    {activeSlide.subtitle && (
                      <p
                        className={`mt-1.5 font-medium ${theme.subtitleClass} ${
                          activeSlide.layout === 'title'
                            ? 'text-base sm:text-xl'
                            : 'text-xs sm:text-base'
                        }`}
                      >
                        {activeSlide.subtitle}
                      </p>
                    )}
                    {renderSlideBodyVisual(activeSlide, false)}
                    {activeSlide.equationLatex && (
                      <div className={`mt-4 rounded-md border ${theme.cardBgClass} px-4 py-2 text-center`}>
                        <KatexFormula latex={activeSlide.equationLatex} displayMode />
                      </div>
                    )}
                  </div>
                )}

                <div className="mt-4 flex items-center justify-between text-[11px] opacity-65">
                  <span className={theme.bodyClass}>{slideFooter.trim() || docTitle}</span>
                  {showSlideNumbers && (
                    <span className={`font-semibold tabular-nums ${theme.bodyClass}`}>
                      {safeIndex + 1} / {slides.length}
                    </span>
                  )}
                </div>
              </div>
            </div>

            {/* Structured Slide Property Editor */}
            {activeSlide && (
              <div className="mx-auto w-full max-w-4xl rounded-lg border border-[#D8DDE6] bg-white p-4 space-y-3">
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                  <div>
                    <label className="block text-[11px] font-semibold text-[#475569] mb-1">
                      Заголовок слайда
                    </label>
                    <input
                      type="text"
                      value={activeSlide.title}
                      onChange={(e) => updateActiveSlide({ title: e.target.value })}
                      className="w-full rounded border border-[#D8DDE6] px-2.5 py-1.5 text-sm font-semibold text-[#1E2430] focus:border-[#C43E1C] focus:outline-none"
                    />
                  </div>
                  <div>
                    <label className="block text-[11px] font-semibold text-[#475569] mb-1">
                      Подзаголовок
                    </label>
                    <input
                      type="text"
                      value={activeSlide.subtitle}
                      onChange={(e) => updateActiveSlide({ subtitle: e.target.value })}
                      className="w-full rounded border border-[#D8DDE6] px-2.5 py-1.5 text-sm text-[#1E2430] focus:border-[#C43E1C] focus:outline-none"
                    />
                  </div>
                </div>

                <div>
                  <label className="block text-[11px] font-semibold text-[#475569] mb-1">
                    {activeSlide.layout === 'metrics'
                      ? 'Карточки KPI (по одной на строку в формате «Значение | Подпись»)'
                      : activeSlide.layout === 'two-col'
                        ? 'Тезисы для двух колонок (каждая строка — отдельный тезис)'
                        : 'Содержимое слайда (тезисы, каждый с новой строки)'}
                  </label>
                  <textarea
                    rows={4}
                    value={activeSlide.body}
                    onChange={(e) => updateActiveSlide({ body: e.target.value })}
                    className="w-full rounded border border-[#D8DDE6] px-2.5 py-2 text-xs sm:text-sm font-mono leading-relaxed text-[#1E2430] focus:border-[#C43E1C] focus:outline-none"
                  />
                </div>

                {notesOpen && (
                  <div>
                    <label className="block text-[11px] font-semibold text-[#475569] mb-1">
                      Заметки докладчика (видны в режиме показа по кнопке N)
                    </label>
                    <textarea
                      rows={2}
                      value={activeSlide.notes || ''}
                      onChange={(e) => updateActiveSlide({ notes: e.target.value })}
                      placeholder="Ключевые тезисы, тайминг и подсказки для выступления..."
                      className="w-full rounded border border-[#E2E8F0] bg-[#FAFBFD] px-2.5 py-1.5 text-xs text-[#334155] focus:border-[#C43E1C] focus:bg-white focus:outline-none"
                    />
                  </div>
                )}
              </div>
            )}
          </div>
        </div>
      )}

      {/* Status Bar */}
      <footer className="no-print hidden md:flex items-center justify-between border-t border-[#D8DDE6] bg-white px-4 py-1 text-[11px] text-[#475569]">
        <div className="flex items-center gap-4">
          <span className="font-semibold text-[#C43E1C]">OmniSlides</span>
          <span className="tabular-nums">
            Слайд {safeIndex + 1} из {slides.length}
          </span>
          <span>Тема: {theme.name}</span>
          <span>Макет: {activeSlide?.layout || 'bullets'}</span>
          <span className="font-mono tabular-nums text-[#64748B]">
            Регламент: ~{formatTimer(totalEstimatedSec)} ({secPerSlide}с/сл.)
          </span>
        </div>
        <div className="flex items-center gap-3">
          <span>Формат: OpenXML {aspectRatio} (.pptx)</span>
          <button
            type="button"
            onClick={() => setPresenting(true)}
            className="font-semibold text-[#C43E1C] hover:underline"
          >
            Запустить показ
          </button>
        </div>
      </footer>

      {/* Fullscreen Presenter Overlay */}
      {presenting && activeSlide && (
        <div
          role="dialog"
          aria-modal="true"
          aria-label="Режим показа слайдов"
          className="fixed inset-0 z-50 flex flex-col bg-[#0B0F17] text-white"
        >
          {/* Top Presenter Bar with Laser Pointer & Annotation Pen */}
          <div className="flex flex-wrap items-center justify-between gap-2 px-4 py-2.5 bg-black/60 border-b border-white/10 text-xs">
            <div className="flex items-center gap-3">
              <span className="font-bold text-white">{docTitle}</span>
              <span className="tabular-nums text-white/75">
                Слайд {safeIndex + 1} / {slides.length}
              </span>
              <span
                className={`tabular-nums font-mono ${
                  elapsedSec > totalEstimatedSec ? 'text-[#F87171] font-semibold' : 'text-[#38BDF8]'
                }`}
              >
                {formatTimer(elapsedSec)} / {formatTimer(totalEstimatedSec)}
              </span>
            </div>

            <div className="flex flex-wrap items-center gap-1.5">
              <button
                type="button"
                onClick={() => setPresenterTool((t) => (t === 'laser' ? 'none' : 'laser'))}
                className={`inline-flex items-center gap-1 rounded px-2.5 py-1 text-xs font-medium ${
                  presenterTool === 'laser' ? 'bg-[#EF4444] text-white' : 'bg-white/10 hover:bg-white/20'
                }`}
              >
                <Crosshair className="h-3.5 w-3.5" />
                <span>Лазер</span>
              </button>
              <button
                type="button"
                onClick={() => setPresenterTool((t) => (t === 'pen' ? 'none' : 'pen'))}
                className={`inline-flex items-center gap-1 rounded px-2.5 py-1 text-xs font-medium ${
                  presenterTool === 'pen' ? 'bg-[#F59E0B] text-white' : 'bg-white/10 hover:bg-white/20'
                }`}
              >
                <PenTool className="h-3.5 w-3.5" />
                <span>Маркер</span>
              </button>
              {penStrokes.length > 0 && (
                <button
                  type="button"
                  onClick={() => setPenStrokes([])}
                  className="inline-flex items-center gap-1 rounded bg-white/10 px-2 py-1 text-xs hover:bg-white/20"
                  title="Стереть рисунки маркера"
                >
                  <Eraser className="h-3.5 w-3.5" />
                </button>
              )}
              <button
                type="button"
                onClick={() => setAutoPlay((v) => !v)}
                className={`inline-flex items-center gap-1 rounded px-2.5 py-1 text-xs font-medium ${
                  autoPlay ? 'bg-[#10B981] text-white' : 'bg-white/10 hover:bg-white/20'
                }`}
              >
                {autoPlay ? <Pause className="h-3.5 w-3.5" /> : <Play className="h-3.5 w-3.5" />}
                <span>{autoPlay ? 'Пауза' : 'Авто (5с)'}</span>
              </button>
              <button
                type="button"
                onClick={() => setPresenterNotesVisible((v) => !v)}
                className={`inline-flex items-center gap-1 rounded px-2.5 py-1 text-xs font-medium ${
                  presenterNotesVisible ? 'bg-[#C43E1C] text-white' : 'bg-white/10 hover:bg-white/20'
                }`}
              >
                <MessageSquareText className="h-3.5 w-3.5" />
                <span>Заметки (N)</span>
              </button>
              <button
                type="button"
                onClick={() => setPresenting(false)}
                className="inline-flex items-center gap-1 rounded bg-white/15 px-2.5 py-1 text-xs font-semibold hover:bg-white/25"
              >
                <X className="h-3.5 w-3.5" />
                <span>Выход (Esc)</span>
              </button>
            </div>
          </div>

          {/* Progress Bar */}
          <div className="h-1 w-full bg-white/10">
            <div
              className="h-full transition-all duration-300"
              style={{
                width: `${((safeIndex + 1) / Math.max(1, slides.length)) * 100}%`,
                backgroundColor: theme.accentHex,
              }}
            />
          </div>

          {/* Interactive Stage with Laser & Pen SVG Overlay */}
          <div className="flex-1 flex items-center justify-center p-4 sm:p-8 overflow-auto">
            <div
              ref={presenterStageRef}
              key={`pres-${transitionKey}`}
              onMouseMove={(e) => {
                const rect = presenterStageRef.current?.getBoundingClientRect();
                if (!rect) return;
                const x = e.clientX - rect.left;
                const y = e.clientY - rect.top;
                if (presenterTool === 'laser') {
                  setLaserPos({ x, y });
                } else if (presenterTool === 'pen' && isDrawing) {
                  setPenStrokes((prev) => {
                    if (prev.length === 0) return [`M ${x.toFixed(1)} ${y.toFixed(1)}`];
                    const next = [...prev];
                    next[next.length - 1] += ` L ${x.toFixed(1)} ${y.toFixed(1)}`;
                    return next;
                  });
                }
              }}
              onMouseDown={(e) => {
                if (presenterTool !== 'pen') return;
                const rect = presenterStageRef.current?.getBoundingClientRect();
                if (!rect) return;
                const x = e.clientX - rect.left;
                const y = e.clientY - rect.top;
                setIsDrawing(true);
                setPenStrokes((prev) => [...prev, `M ${x.toFixed(1)} ${y.toFixed(1)}`]);
              }}
              onMouseUp={() => setIsDrawing(false)}
              onMouseLeave={() => {
                setIsDrawing(false);
                setLaserPos(null);
              }}
              className={`relative w-full ${aspectRatio === '4:3' ? 'max-w-4xl aspect-[4/3]' : 'max-w-5xl aspect-video'} rounded-xl border ${theme.bgClass} ${theme.borderClass} shadow-2xl p-6 sm:p-12 flex flex-col justify-between overflow-hidden select-none ${
                presenterTool === 'laser' ? 'cursor-none' : presenterTool === 'pen' ? 'cursor-crosshair' : ''
              } ${transitionAnimClass}`}
            >
              <div
                className={`flex-1 flex flex-col ${
                  activeSlide.layout === 'title' ? 'justify-center' : 'justify-start'
                }`}
              >
                <h1
                  className={`font-bold tracking-tight ${theme.titleClass} ${
                    activeSlide.layout === 'title' ? 'text-3xl sm:text-5xl' : 'text-2xl sm:text-4xl'
                  }`}
                >
                  {activeSlide.title}
                </h1>
                {activeSlide.subtitle && (
                  <p className={`mt-2 text-base sm:text-2xl font-medium ${theme.subtitleClass}`}>
                    {activeSlide.subtitle}
                  </p>
                )}
                {renderSlideBodyVisual(activeSlide, false)}
              </div>

              {/* Live Annotation Pen SVG Layer */}
              {penStrokes.length > 0 && (
                <svg className="pointer-events-none absolute inset-0 h-full w-full z-20">
                  {penStrokes.map((d, idx) => (
                    <path
                      key={idx}
                      d={d}
                      fill="none"
                      stroke="#EF4444"
                      strokeWidth="3.5"
                      strokeLinecap="round"
                      strokeLinejoin="round"
                    />
                  ))}
                </svg>
              )}

              {/* Live Glowing Red Laser Pointer */}
              {presenterTool === 'laser' && laserPos && (
                <div
                  aria-hidden="true"
                  style={{ left: laserPos.x - 8, top: laserPos.y - 8 }}
                  className="pointer-events-none absolute z-30 h-4 w-4 rounded-full bg-[#EF4444] shadow-[0_0_16px_4px_rgba(239,68,68,0.85)]"
                />
              )}
            </div>
          </div>

          {/* Presenter Notes & Live Next-Slide Preview Split Drawer */}
          {presenterNotesVisible && (
            <div className="mx-auto mb-2 w-full max-w-5xl grid grid-cols-1 md:grid-cols-3 gap-3 px-4">
              <div className="md:col-span-2 rounded-lg border border-white/15 bg-black/80 px-4 py-3 text-xs text-white/90">
                <div className="mb-1 flex items-center justify-between text-[10px] font-semibold uppercase tracking-wider text-white/50">
                  <span>Заметки докладчика</span>
                  <span className="font-mono text-[#38BDF8]">Таймер {formatTimer(elapsedSec)}</span>
                </div>
                <p className="leading-relaxed">
                  {activeSlide.notes?.trim() || 'Для этого слайда заметки не добавлены.'}
                </p>
              </div>
              <div className="rounded-lg border border-white/15 bg-black/80 px-3 py-2.5 text-xs text-white/90">
                <div className="mb-1.5 text-[10px] font-semibold uppercase tracking-wider text-white/50">
                  Следующий слайд
                </div>
                {nextSlide ? (
                  <button
                    type="button"
                    onClick={() => setActiveIndex(safeIndex + 1)}
                    className={`block w-full rounded border ${theme.bgClass} ${theme.borderClass} p-2 text-left transition-transform hover:scale-[1.01]`}
                  >
                    <div className={`text-[11px] font-bold truncate ${theme.titleClass}`}>
                      {safeIndex + 2}. {nextSlide.title}
                    </div>
                    <div className={`text-[9px] truncate ${theme.subtitleClass}`}>
                      {nextSlide.subtitle}
                    </div>
                  </button>
                ) : (
                  <div className="rounded border border-white/10 bg-white/5 px-2.5 py-3 text-[11px] text-white/60">
                    Это последний слайд презентации.
                  </div>
                )}
              </div>
            </div>
          )}

          {/* Bottom Controls */}
          <div className="flex items-center justify-center gap-4 pb-4 pt-1">
            <button
              type="button"
              onClick={() => setActiveIndex((i) => Math.max(0, i - 1))}
              disabled={safeIndex === 0}
              className="inline-flex items-center gap-1.5 rounded bg-white/10 px-4 py-2 text-xs font-semibold hover:bg-white/20 disabled:opacity-30"
            >
              <ArrowLeft className="h-4 w-4" />
              <span>Назад</span>
            </button>
            <button
              type="button"
              onClick={() => setActiveIndex((i) => Math.min(slides.length - 1, i + 1))}
              disabled={safeIndex >= slides.length - 1}
              className="inline-flex items-center gap-1.5 rounded bg-[#C43E1C] px-4 py-2 text-xs font-semibold text-white hover:bg-[#A33315] disabled:opacity-30"
            >
              <span>Далее</span>
              <ArrowRight className="h-4 w-4" />
            </button>
          </div>
        </div>
      )}

      <SlidesKonvaCanvasModal
        open={showKonvaModal}
        slideTitle={activeSlide?.title || docTitle}
        accentHex={theme.accentHex}
        onClose={() => setShowKonvaModal(false)}
        onInsertPngToSlide={(pngDataUrl) => {
          updateActiveSlide({ imageDataUrl: pngDataUrl });
          setShowKonvaModal(false);
          onNotify('Векторная композиция Konva (PNG 2×) вставлена на текущий слайд.');
        }}
        onNotify={onNotify}
      />
    </div>
  );
}
