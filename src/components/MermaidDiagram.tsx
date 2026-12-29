import { useEffect, useId, useState } from 'react';
import mermaid from 'mermaid';

let mermaidInitialized = false;

function ensureMermaidInit() {
  if (mermaidInitialized) return;
  mermaid.initialize({
    startOnLoad: false,
    theme: 'default',
    securityLevel: 'strict',
    fontFamily: 'Manrope, system-ui, sans-serif',
  });
  mermaidInitialized = true;
}

export interface MermaidPreset {
  id: string;
  label: string;
  code: string;
}

export const MERMAID_SMARTART_PRESETS: MermaidPreset[] = [
  {
    id: 'flowchart',
    label: 'Блок-схема процесса',
    code: `flowchart LR
  A[Заявка] --> B{Аудит данных}
  B -->|Утверждено| C[Реализация Rust/Tauri]
  B -->|Доработка| D[Корректировка ТЗ]
  D --> B
  C --> E[Релиз Windows & Android]`,
  },
  {
    id: 'gantt',
    label: 'Диаграмма Ганта',
    code: `gantt
  title Дорожная карта Q1–Q2
  dateFormat YYYY-MM-DD
  section Ядро
  Архитектура Rust :done, a1, 2026-01-05, 20d
  Движок Excel 459+ :active, a2, after a1, 25d
  section Релиз
  Сборка Win .exe + Android .apk :a3, after a2, 15d`,
  },
  {
    id: 'org',
    label: 'Оргструктура (SmartArt)',
    code: `graph TD
  CEO[Руководитель проекта] --> DEV[Инженерный блок]
  CEO --> PROD[Продукт и Дизайн]
  CEO --> QA[Контроль качества]
  DEV --> RUST[Rust + Tauri v2]
  DEV --> AI[ИИ Copilot Engine]`,
  },
  {
    id: 'sequence',
    label: 'Диаграмма взаимодействия',
    code: `sequenceDiagram
  participant U as Пользователь
  participant O as OmniOffice (Rust)
  participant AI as Gemini / Ollama
  U->>O: Открыть .docx / .xlsx
  O->>AI: Анализ и расчёт формул
  AI-->>O: Готовый результат
  O-->>U: Вставка в 1 клик`,
  },
  {
    id: 'mindmap',
    label: 'Интеллект-карта (Mindmap)',
    code: `mindmap
  root((OmniOffice))
    OmniWord
      Mammoth .docx
      KaTeX и SmartArt
      Redline Diff
    OmniExcel
      HyperFormula 459+
      Chart.js Графики
      SheetJS .xlsx/.ods
    OmniSlides
      PptxGenJS .pptx
      Мастер-бренд`,
  },
  {
    id: 'pie',
    label: 'Структура бюджета',
    code: `pie showData
  title Распределение ресурсов (%)
  "Разработка Rust" : 45
  "ИИ и Формулы" : 25
  "Дизайн и UX" : 15
  "Тестирование QA" : 15`,
  },
];

export async function renderMermaidToSvgDataUrl(
  code: string,
  renderId = 'diagram'
): Promise<string> {
  ensureMermaidInit();
  const safeId = `mmd_${renderId.replace(/[^a-zA-Z0-9_]/g, '_')}_${Date.now()}`;
  const { svg } = await mermaid.render(safeId, code.trim());
  const normalizedSvg = svg.includes('xmlns=')
    ? svg
    : svg.replace('<svg', '<svg xmlns="http://www.w3.org/2000/svg"');
  return `data:image/svg+xml;charset=utf-8,${encodeURIComponent(normalizedSvg)}`;
}

/**
 * Converts a Mermaid SVG data URL into a high-resolution PNG Data URL (for Word .docx & PowerPoint .pptx).
 */
export async function renderMermaidToPngDataUrl(
  code: string,
  renderId = 'diagram'
): Promise<string> {
  const svgUrl = await renderMermaidToSvgDataUrl(code, renderId);
  return new Promise((resolve) => {
    const img = new Image();
    img.onload = () => {
      try {
        const w = Math.max(640, img.naturalWidth || 840);
        const h = Math.max(360, img.naturalHeight || 460);
        const canvas = document.createElement('canvas');
        canvas.width = w * 2;
        canvas.height = h * 2;
        const ctx = canvas.getContext('2d');
        if (!ctx) {
          resolve(svgUrl);
          return;
        }
        ctx.fillStyle = '#FFFFFF';
        ctx.fillRect(0, 0, canvas.width, canvas.height);
        ctx.scale(2, 2);
        ctx.drawImage(img, 0, 0, w, h);
        resolve(canvas.toDataURL('image/png'));
      } catch {
        resolve(svgUrl);
      }
    };
    img.onerror = () => resolve(svgUrl);
    img.src = svgUrl;
  });
}

interface MermaidDiagramProps {
  code: string;
  className?: string;
}

export function MermaidDiagram({ code, className = '' }: MermaidDiagramProps) {
  const reactId = useId();
  const [svgUrl, setSvgUrl] = useState<string | null>(null);
  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    let cancelled = false;
    const trimmed = code.trim();
    if (!trimmed) {
      setSvgUrl(null);
      setError(null);
      return;
    }

    void renderMermaidToSvgDataUrl(trimmed, reactId)
      .then((url) => {
        if (!cancelled) {
          setSvgUrl(url);
          setError(null);
        }
      })
      .catch((err: unknown) => {
        if (!cancelled) {
          setError(err instanceof Error ? err.message : 'Синтаксическая ошибка Mermaid');
        }
      });

    return () => {
      cancelled = true;
    };
  }, [code, reactId]);

  if (error) {
    return (
      <div className={`rounded border border-[#FECACA] bg-[#FEF2F2] p-2 text-[11px] text-[#B91C1C] ${className}`}>
        Ошибка схемы Mermaid: {error}
      </div>
    );
  }

  if (!svgUrl) {
    return (
      <div className={`rounded border border-[#E2E8F0] bg-[#F8FAFC] p-3 text-center text-[11px] text-[#64748B] ${className}`}>
        Рендеринг диаграммы SmartArt...
      </div>
    );
  }

  return (
    <div className={`flex items-center justify-center rounded border border-[#E2E8F0] bg-white p-2 overflow-auto ${className}`}>
      <img src={svgUrl} alt="SmartArt диаграмма (Mermaid)" className="max-w-full max-h-72 object-contain" />
    </div>
  );
}
