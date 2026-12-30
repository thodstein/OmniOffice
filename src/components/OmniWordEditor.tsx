import { useEffect, useMemo, useRef, useState } from 'react';
import { EditorContent, useEditor } from '@tiptap/react';
import StarterKit from '@tiptap/starter-kit';
import TextAlign from '@tiptap/extension-text-align';
import { Color, TextStyle } from '@tiptap/extension-text-style';
import FontFamily from '@tiptap/extension-font-family';
import Highlight from '@tiptap/extension-highlight';
import Subscript from '@tiptap/extension-subscript';
import Superscript from '@tiptap/extension-superscript';
import { Table, TableCell, TableHeader, TableRow } from '@tiptap/extension-table';
import TaskList from '@tiptap/extension-task-list';
import TaskItem from '@tiptap/extension-task-item';
import Image from '@tiptap/extension-image';
import Placeholder from '@tiptap/extension-placeholder';
import {
  AlignCenter,
  AlignJustify,
  AlignLeft,
  AlignRight,
  Archive,
  Bold,
  BookOpen,
  Braces,
  Calculator,
  Calendar,
  Camera,
  CheckSquare,
  Code2,
  Columns,
  Download,
  Eraser,
  Eye,
  FileCode2,
  FileDown,
  FilePlus2,
  FileSignature,
  FileText,
  GitCompareArrows,
  Hash,
  Heading1,
  Heading2,
  Heading3,
  Highlighter,
  History,
  ImagePlus,
  Italic,
  Link2,
  List,
  ListOrdered,
  ListTree,
  Maximize2,
  MessageSquare,
  Mic,
  MicOff,
  Minus,
  Network,
  Paintbrush,
  Printer,
  Barcode,
  PenTool,
  QrCode,
  Quote,
  Redo2,
  RotateCcw,
  Rows,
  Ruler,
  ScanText,
  Scissors,
  Search,
  Sigma,
  Sparkles,
  Stamp,
  Strikethrough,
  Subscript as SubscriptIcon,
  Superscript as SuperscriptIcon,
  Table as TableIcon,
  Trash2,
  Type,
  Underline as UnderlineIcon,
  Undo2,
  Upload,
  Volume2,
  VolumeX,
  Wand2,
  X,
} from 'lucide-react';
import { KatexFormula } from './KatexFormula';
import {
  MermaidDiagram,
  MERMAID_SMARTART_PRESETS,
  renderMermaidToPngDataUrl,
} from './MermaidDiagram';
import { SignaturePadModal } from './SignaturePadModal';
import { isNativeTauriRuntime, saveNativeDocument } from '../services/nativeBridge';
import { synthesizeGeminiSpeech } from '../services/aiCopilotService';
import { buildRichDocxBlob, parseDocxToRichHtml, plainTextToRichHtml } from '../utils/richDocxCodec';
import { buildNativePdfBlob } from '../utils/pdfDonorEngine';
import { extractPdfTextToWordHtml } from '../utils/pdfReaderDonor';
import {
  buildMailMergeZipBlob,
  generateBarcodeDataUrl,
  parseCsvAuto,
  renderMailMergeDocument,
  type BarcodeFormatType,
} from '../utils/mailMergeDonor';
import {
  computeWordRedlineDiff,
  generateQrCodeDataUrl,
  markdownToWordHtml,
  wordHtmlToMarkdown,
} from '../utils/wordDiffDonor';
import { computeLineDiff } from '../utils/versionDiff';
import { computeWordReadability } from '../utils/wordAnalytics';
import { solveMathCasExpression, type MathCasMode } from '../utils/mathCasDonor';
import { sanitizeOfficeHtml } from '../utils/structuredDataDonor';
import { captureElementToPngDataUrl, recognizeImageOfflineOcr } from '../utils/offlineOcrDonor';
import {
  compressDocumentSnapshot,
  HIGHLIGHT_LANGUAGES,
  renderHighlightedCodeBlockHtml,
  type HighlightLangId,
} from '../utils/wave6Donors';
import { WordProModal } from './WordProModal';
import { applyTypographyFixes } from '../utils/wordProEngine';
import {
  applyWordReplaceText,
  applyWordTextRedlines,
  sanitizeCommandHtml,
  type DocumentCommandOp,
} from '../utils/aiDocumentActions';

export interface WordCommentItem {
  id: string;
  author: string;
  text: string;
  createdAt: string;
  resolved: boolean;
}

export interface WordSnapshotItem {
  id: string;
  label: string;
  createdAt: string;
  html: string;
  plainText: string;
}

export interface WordDocumentState {
  title: string;
  html: string;
  plainText: string;
  comments?: WordCommentItem[];
  headerText?: string;
  footerText?: string;
  watermarkText?: string;
}

interface OmniWordEditorProps {
  initialTitle?: string;
  initialHtml?: string;
  incomingDoc?: { id: string; title: string; content: string } | null;
  onConsumeIncoming?: () => void;
  incomingAppendHtml?: { id: string; html: string } | null;
  onConsumeAppendHtml?: () => void;
  incomingCommands?: { id: string; ops: DocumentCommandOp[] } | null;
  onConsumeCommands?: () => void;
  onOpenProToolkit?: () => void;
  onAskAiAboutSelection?: (prompt: string) => void;
  darkChrome?: boolean;
  onChangeState: (state: WordDocumentState) => void;
  onNotify: (msg: string) => void;
}

type WordRibbonTab = 'Файл' | 'Главная' | 'Вставка' | 'Макет' | 'Рецензирование' | 'Вид';

interface OutlineHeading {
  level: 1 | 2 | 3;
  text: string;
  index: number;
}

const DEFAULT_WORD_HTML = `<h1>Квартальный план и спецификация OmniOffice</h1>
<p><strong>OmniOffice</strong> — локальный офисный пакет для <strong>Windows</strong> и <strong>Android</strong> на нативном ядре <strong>Rust + Tauri v2</strong>. Документы сохраняются на устройстве с полной поддержкой форматирования, таблиц и экспорта в открытый формат <code>.docx</code>.</p>
<h2>1. Ключевые параметры рабочего пакета</h2>
<table>
  <tbody>
    <tr>
      <th>Модуль</th>
      <th>Возможности</th>
      <th>Формат</th>
      <th>Платформы</th>
    </tr>
    <tr>
      <td><strong>OmniWord</strong></td>
      <td>WYSIWYG-редактор, таблицы, списки, изображения, навигация</td>
      <td>.docx / .html / PDF</td>
      <td>Windows + Android</td>
    </tr>
    <tr>
      <td><strong>OmniExcel</strong></td>
      <td>450+ формул HyperFormula (EN + RU), SheetJS (.xlsx/.xls/.ods), сценарии What-If, макросы</td>
      <td>.xlsx / .ods / .csv / .json</td>
      <td>Windows + Android</td>
    </tr>
    <tr>
      <td><strong>OmniSlides</strong></td>
      <td>PptxGenJS .pptx с нативными графиками и таблицами, KaTeX формулы, образец слайдов</td>
      <td>.pptx / .html</td>
      <td>Windows + Android</td>
    </tr>
  </tbody>
</table>
<h2>2. Контрольный список задач</h2>
<ul data-type="taskList">
  <li data-type="taskItem" data-checked="true"><p>Настроить локальное хранение документов без зависимости от Google-сервисов</p></li>
  <li data-type="taskItem" data-checked="true"><p>Проверить экспорт таблиц и стилей в стандартный Microsoft Word (.docx)</p></li>
  <li data-type="taskItem" data-checked="false"><p>Собрать установочные файлы Windows (.exe) и Android (.apk) через Rust</p></li>
</ul>
<blockquote><p>Совет: кликните в любой абзац или ячейку таблицы выше, чтобы редактировать текст напрямую, как в настольном Microsoft Word.</p></blockquote>`;

const WORD_TEMPLATES: Array<{ id: string; label: string; title: string; html: string }> = [
  {
    id: 'blank',
    label: 'Пустой лист',
    title: 'Новый_документ.docx',
    html: '<p></p>',
  },
  {
    id: 'contract',
    label: 'Договор',
    title: 'Договор_услуг.docx',
    html: `<h1>ДОГОВОР ОКАЗАНИЯ УСЛУГ № ___</h1>
<p><em>г. Москва · ${new Date().toLocaleDateString('ru-RU')}</em></p>
<h2>1. Предмет договора</h2>
<p>Исполнитель обязуется выполнить работы в согласованные сроки, а Заказчик обязуется принять и оплатить результат согласно спецификации ниже.</p>
<table><tbody><tr><th>№</th><th>Наименование этапа</th><th>Срок</th><th>Стоимость, ₽</th></tr><tr><td>1</td><td>Разработка и тестирование</td><td>10 рабочих дней</td><td>120 000</td></tr><tr><td>2</td><td>Передача и сопровождение</td><td>5 рабочих дней</td><td>45 000</td></tr></tbody></table>
<h2>2. Подписи сторон</h2>
<p>Заказчик: ___________________ &nbsp;&nbsp;&nbsp; Исполнитель: ___________________</p>`,
  },
  {
    id: 'meeting',
    label: 'Протокол встречи',
    title: 'Протокол_встречи.docx',
    html: `<h1>Протокол рабочего совещания</h1>
<p><strong>Дата:</strong> ${new Date().toLocaleDateString('ru-RU')} · <strong>Участники:</strong> Руководитель проекта, Разработка, Аналитика</p>
<h2>Принятые решения</h2>
<ol><li><p>Утвердить единый формат хранения OpenXML (.docx / .xlsx / .pptx).</p></li><li><p>Зафиксировать релизную сборку под Windows и Android.</p></li></ol>
<h2>Поручения</h2>
<ul data-type="taskList"><li data-type="taskItem" data-checked="false"><p>Подготовить итоговый отчёт до пятницы</p></li><li data-type="taskItem" data-checked="false"><p>Проверить резервное копирование на внешний носитель</p></li></ul>`,
  },
  {
    id: 'report',
    label: 'Аналитический отчёт',
    title: 'Отчёт_Q4.docx',
    html: `<h1>Аналитический отчёт по результатам квартала</h1>
<h2>Краткое резюме</h2>
<p>По итогам отчётного периода ключевые показатели производительности и надёжности превысили плановые ориентиры.</p>
<table><tbody><tr><th>Показатель</th><th>План</th><th>Факт</th><th>Отклонение</th></tr><tr><td>Скорость запуска</td><td>&lt; 1.0 с</td><td>0.35 с</td><td><strong>+65%</strong></td></tr><tr><td>Потребление ОЗУ</td><td>&lt; 60 МБ</td><td>28 МБ</td><td><strong>+53%</strong></td></tr></tbody></table>`,
  },
];

const TEXT_COLORS = ['#1E2430', '#185ABD', '#107C41', '#C43E1C', '#7C3AED', '#64748B'];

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

const STORAGE_KEY_WORD = 'omnioffice_pro_word_v3';

const SPECIAL_SYMBOLS = [
  '©', '®', '™', '§', '№', '₽', '€', '$', '£', '±', '×', '÷',
  '≤', '≥', '≠', '≈', '→', '←', '↑', '↓', '•', '—', '«»', '°', '∞', '√',
];

function htmlToMarkdown(html: string): string {
  const parser = new DOMParser();
  const doc = parser.parseFromString(html, 'text/html');
  const lines: string[] = [];

  const walk = (node: ChildNode): string => {
    if (node.nodeType === Node.TEXT_NODE) return node.textContent || '';
    if (node.nodeType !== Node.ELEMENT_NODE) return '';
    const el = node as HTMLElement;
    const tag = el.tagName.toLowerCase();
    const inner = Array.from(el.childNodes).map(walk).join('');
    if (tag === 'strong' || tag === 'b') return `**${inner}**`;
    if (tag === 'em' || tag === 'i') return `*${inner}*`;
    if (tag === 'code') return `\`${inner}\``;
    if (tag === 'a') return `[${inner}](${el.getAttribute('href') || ''})`;
    if (tag === 'br') return '\n';
    return inner;
  };

  for (const child of Array.from(doc.body.children)) {
    const tag = child.tagName.toLowerCase();
    if (tag === 'h1') lines.push(`# ${child.textContent?.trim() || ''}`, '');
    else if (tag === 'h2') lines.push(`## ${child.textContent?.trim() || ''}`, '');
    else if (tag === 'h3') lines.push(`### ${child.textContent?.trim() || ''}`, '');
    else if (tag === 'blockquote') lines.push(`> ${child.textContent?.trim() || ''}`, '');
    else if (tag === 'hr') lines.push('---', '');
    else if (tag === 'ul' || tag === 'ol') {
      const items = Array.from(child.querySelectorAll(':scope > li'));
      items.forEach((li, idx) => {
        const prefix = tag === 'ol' ? `${idx + 1}. ` : '- ';
        lines.push(`${prefix}${Array.from(li.childNodes).map(walk).join('').trim()}`);
      });
      lines.push('');
    } else if (tag === 'table') {
      const rows = Array.from(child.querySelectorAll('tr'));
      rows.forEach((tr, rIdx) => {
        const cells = Array.from(tr.querySelectorAll('th, td')).map((c) =>
          (c.textContent || '').trim().replace(/\|/g, '\\|')
        );
        lines.push(`| ${cells.join(' | ')} |`);
        if (rIdx === 0) lines.push(`| ${cells.map(() => '---').join(' | ')} |`);
      });
      lines.push('');
    } else {
      const txt = Array.from(child.childNodes).map(walk).join('').trim();
      if (txt) lines.push(txt, '');
    }
  }
  return lines.join('\n').trim();
}

export function OmniWordEditor({
  initialTitle = 'Документ_1.docx',
  initialHtml,
  incomingDoc,
  onConsumeIncoming,
  incomingAppendHtml,
  onConsumeAppendHtml,
  incomingCommands,
  onConsumeCommands,
  onOpenProToolkit,
  onAskAiAboutSelection,
  darkChrome = false,
  onChangeState,
  onNotify,
}: OmniWordEditorProps) {
  const savedWord = useMemo(() => {
    try {
      const raw = localStorage.getItem(STORAGE_KEY_WORD);
      if (!raw) return null;
      return JSON.parse(raw) as {
        title?: string;
        html?: string;
        headerText?: string;
        footerText?: string;
        watermarkText?: string;
        pageColor?: 'white' | 'cream' | 'sepia' | 'slate';
        pageBorder?: 'none' | 'thin' | 'double';
        comments?: WordCommentItem[];
        snapshots?: WordSnapshotItem[];
      };
    } catch {
      return null;
    }
  }, []);

  const [ribbonTab, setRibbonTab] = useState<WordRibbonTab>('Главная');
  const [title, setTitle] = useState(savedWord?.title || initialTitle);
  const [fontFamily, setFontFamily] = useState<'Manrope, sans-serif' | 'Georgia, serif' | '"JetBrains Mono", monospace'>('Manrope, sans-serif');
  const [fontSizePt, setFontSizePt] = useState<number>(14);
  const [lineHeight, setLineHeight] = useState<number>(1.65);
  const [orientation, setOrientation] = useState<'portrait' | 'landscape'>('portrait');
  const [marginMode, setMarginMode] = useState<'normal' | 'narrow' | 'wide'>('normal');
  const [headerText, setHeaderText] = useState(savedWord?.headerText ?? 'OmniOffice · Документ');
  const [footerText, setFooterText] = useState(savedWord?.footerText ?? 'OmniOffice (Rust) · Стр. 1');
  const [watermarkText, setWatermarkText] = useState(savedWord?.watermarkText ?? '');
  const [pageColor, setPageColor] = useState<'white' | 'cream' | 'sepia' | 'slate'>(
    savedWord?.pageColor ?? 'white'
  );
  const [pageBorder, setPageBorder] = useState<'none' | 'thin' | 'double'>(
    savedWord?.pageBorder ?? 'none'
  );
  const [zoom, setZoom] = useState<number>(100);
  const [showRuler, setShowRuler] = useState(true);
  const [showOutline, setShowOutline] = useState(true);
  const [showComments, setShowComments] = useState(false);
  const [showVersions, setShowVersions] = useState(false);
  const [showSymbols, setShowSymbols] = useState(false);
  const [showFindBar, setShowFindBar] = useState(false);
  const [findText, setFindText] = useState('');
  const [replaceText, setReplaceText] = useState('');
  const [showLinkInput, setShowLinkInput] = useState(false);
  const [linkUrlDraft, setLinkUrlDraft] = useState('https://');
  const [focusMode, setFocusMode] = useState(false);
  const [readingMode, setReadingMode] = useState(false);
  const [readOnly, setReadOnly] = useState(false);
  const [comments, setComments] = useState<WordCommentItem[]>(
    savedWord?.comments ?? [
      {
        id: 'c-init',
        author: 'Рецензент',
        text: 'Таблица и структура разделов готовы к экспорту в .docx.',
        createdAt: 'Сегодня',
        resolved: false,
      },
    ]
  );
  const [snapshots, setSnapshots] = useState<WordSnapshotItem[]>(savedWord?.snapshots ?? []);
  const [diffSnapshotId, setDiffSnapshotId] = useState<string | null>(null);
  const [commentDraft, setCommentDraft] = useState('');
  const [headings, setHeadings] = useState<OutlineHeading[]>([]);
  const [plainTextSnapshot, setPlainTextSnapshot] = useState('');
  const [miniToolbarPos, setMiniToolbarPos] = useState<{ top: number; left: number } | null>(null);
  const [isDictating, setIsDictating] = useState(false);
  const [isSpeaking, setIsSpeaking] = useState(false);
  const [showMailMerge, setShowMailMerge] = useState(false);
  const [mergeFields, setMergeFields] = useState<Record<string, string>>({
    Компания: 'ООО «Технологии Будущего»',
    Директор: 'Иванов А.С.',
    Дата: new Date().toLocaleDateString('ru-RU'),
    Сумма: '215 000 ₽',
  });
  const [wordGoal, setWordGoal] = useState<number>(300);
  const [columnsCount, setColumnsCount] = useState<1 | 2>(1);
  const [footnoteCounter, setFootnoteCounter] = useState<number>(1);
  const [showSlashBar, setShowSlashBar] = useState<boolean>(false);
  const [newMergeKey, setNewMergeKey] = useState('');
  const [newMergeVal, setNewMergeVal] = useState('');
  const [formatPainterMarks, setFormatPainterMarks] = useState<{
    bold: boolean;
    italic: boolean;
    underline: boolean;
    strike: boolean;
    superscript: boolean;
    subscript: boolean;
    color?: string;
    highlight?: string;
  } | null>(null);
  const [showEquationBar, setShowEquationBar] = useState(false);
  const [equationLatex, setEquationLatex] = useState('x = \\frac{-b \\pm \\sqrt{b^2 - 4ac}}{2a}');
  const [showSmartArtBar, setShowSmartArtBar] = useState(false);
  const [smartArtCode, setSmartArtCode] = useState(MERMAID_SMARTART_PRESETS[0].code);
  const [showQrBar, setShowQrBar] = useState(false);
  const [qrPayload, setQrPayload] = useState('https://omnioffice.local/docs');
  const [showRedlineBar, setShowRedlineBar] = useState(false);
  const [redlineBaseline, setRedlineBaseline] = useState('');
  const [isTtsLoading, setIsTtsLoading] = useState(false);
  const [ttsAudioUrl, setTtsAudioUrl] = useState<string | null>(null);
  const [signatureModalOpen, setSignatureModalOpen] = useState(false);
  const [showBarcodeBar, setShowBarcodeBar] = useState(false);
  const [barcodeValue, setBarcodeValue] = useState('OMNI-2026-0042');
  const [barcodeFormat, setBarcodeFormat] = useState<BarcodeFormatType>('CODE128');
  const [mailMergeCsv, setMailMergeCsv] = useState(
    'Имя;Компания;Сумма\nИван Петров;ООО Альфа-Тех;145 000 ₽\nЕлена Смирнова;АО Вектор Плюс;280 000 ₽\nДмитрий Орлов;ИП Орлов;95 000 ₽'
  );
  const [isBatchMerging, setIsBatchMerging] = useState(false);
  const [dropCapEnabled, setDropCapEnabled] = useState(false);
  const [showLineNumbers, setShowLineNumbers] = useState(false);
  const [autoCorrectEnabled, setAutoCorrectEnabled] = useState(true);
  const [isOfflineOcrBusy, setIsOfflineOcrBusy] = useState(false);
  const [ocrProgress, setOcrProgress] = useState(0);
  const [showWordCasBar, setShowWordCasBar] = useState(false);
  const [wordCasExpr, setWordCasExpr] = useState('120 km/h to m/s');
  const [wordCasMode, setWordCasMode] = useState<MathCasMode>('evaluate');
  const [showCodeBar, setShowCodeBar] = useState(false);
  const [codeLang, setCodeLang] = useState<HighlightLangId>('rust');
  const [codeDraft, setCodeDraft] = useState('fn main() {\n    println!("OmniOffice v1.1 — Rust + Tauri v2");\n}');
  const [wordProModalOpen, setWordProModalOpen] = useState(false);
  const [pageHeaderText, setPageHeaderText] = useState('OmniOffice · Рабочий документ');
  const [pageFooterText, setPageFooterText] = useState('Страница {page} · Локальное хранение');

  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const imgInputRef = useRef<HTMLInputElement | null>(null);
  const ocrInputRef = useRef<HTMLInputElement | null>(null);
  const pageContainerRef = useRef<HTMLDivElement | null>(null);
  const paperSheetRef = useRef<HTMLDivElement | null>(null);
  const speechRecRef = useRef<{ stop: () => void } | null>(null);
  const formatPainterRef = useRef(formatPainterMarks);
  formatPainterRef.current = formatPainterMarks;

  const editor = useEditor({
    extensions: [
      StarterKit.configure({
        heading: { levels: [1, 2, 3] },
        link: { openOnClick: false },
      }),
      TextStyle,
      FontFamily,
      Color,
      Highlight.configure({ multicolor: true }),
      Superscript,
      Subscript,
      TextAlign.configure({ types: ['heading', 'paragraph'] }),
      Table.configure({ resizable: true }),
      TableRow,
      TableHeader,
      TableCell,
      TaskList,
      TaskItem.configure({ nested: true }),
      Image.configure({ allowBase64: true }),
      Placeholder.configure({ placeholder: 'Начните печатать документ...' }),
    ],
    content: initialHtml
      ? plainTextToRichHtml(initialHtml)
      : savedWord?.html || DEFAULT_WORD_HTML,
    editable: !readOnly,
    editorProps: {
      attributes: {
        class: 'omni-prose min-h-[580px]',
        'aria-label': 'Редактор документа OmniWord',
      },
    },
    onUpdate: ({ editor: ed }) => {
      const html = ed.getHTML();
      const plain = ed.getText();
      setPlainTextSnapshot(plain);
      extractHeadingsFromEditor(ed);
      onChangeState({ title, html, plainText: plain, comments, headerText, footerText, watermarkText });
    },
    onSelectionUpdate: ({ editor: ed }) => {
      const { from, to } = ed.state.selection;
      if (from !== to && formatPainterRef.current && !readOnly) {
        const m = formatPainterRef.current;
        let chain = ed.chain().focus().unsetAllMarks();
        if (m.bold) chain = chain.setBold();
        if (m.italic) chain = chain.setItalic();
        if (m.underline) chain = chain.setUnderline();
        if (m.strike) chain = chain.setStrike();
        if (m.superscript) chain = chain.setSuperscript();
        if (m.subscript) chain = chain.setSubscript();
        if (m.color) chain = chain.setColor(m.color);
        if (m.highlight) chain = chain.setHighlight({ color: m.highlight });
        chain.run();
        setFormatPainterMarks(null);
        onNotify('Формат по образцу применён к выделенному фрагменту.');
        return;
      }
      if (from === to || readOnly) {
        setMiniToolbarPos(null);
        return;
      }
      const sel = window.getSelection();
      if (!sel || sel.rangeCount === 0) {
        setMiniToolbarPos(null);
        return;
      }
      const rect = sel.getRangeAt(0).getBoundingClientRect();
      if (rect.width > 0 && rect.top > 70) {
        setMiniToolbarPos({
          top: Math.max(56, rect.top - 44),
          left: Math.min(window.innerWidth - 260, Math.max(16, rect.left + rect.width / 2 - 120)),
        });
      } else {
        setMiniToolbarPos(null);
      }
    },
  });

  const extractHeadingsFromEditor = (ed: ReturnType<typeof useEditor>) => {
    if (!ed) return;
    const list: OutlineHeading[] = [];
    let idx = 0;
    ed.state.doc.descendants((node) => {
      if (node.type.name === 'heading') {
        const level = (node.attrs.level as 1 | 2 | 3) || 1;
        const text = node.textContent.trim();
        if (text) {
          list.push({ level, text, index: idx });
        }
        idx += 1;
      }
    });
    setHeadings(list);
  };

  useEffect(() => {
    if (!editor) return;
    editor.setEditable(!(readOnly || readingMode));
  }, [editor, readOnly, readingMode]);

  // Auto-persist Word state to localStorage + notify parent
  useEffect(() => {
    if (!editor) return;
    const html = editor.getHTML();
    const plain = editor.getText();
    setPlainTextSnapshot(plain);
    extractHeadingsFromEditor(editor);
    onChangeState({ title, html, plainText: plain, comments, headerText, footerText, watermarkText });
    try {
      localStorage.setItem(
        STORAGE_KEY_WORD,
        JSON.stringify({
          title,
          html,
          headerText,
          footerText,
          watermarkText,
          pageColor,
          pageBorder,
          comments,
          snapshots: snapshots.slice(0, 12),
        })
      );
    } catch {
      // ignore storage quota
    }
  }, [editor, title, plainTextSnapshot, comments, headerText, footerText, watermarkText, pageColor, pageBorder, snapshots]);

  // Apply externally loaded document (.docx / Drive / Native FS / Backup)
  useEffect(() => {
    if (!incomingDoc || !editor) return;
    setTitle(incomingDoc.title.endsWith('.docx') ? incomingDoc.title : `${incomingDoc.title}.docx`);
    const rich = plainTextToRichHtml(incomingDoc.content);
    editor.commands.setContent(rich);
    extractHeadingsFromEditor(editor);
    setPlainTextSnapshot(editor.getText());
    onConsumeIncoming?.();
  }, [incomingDoc, editor, onConsumeIncoming]);

  // Append cross-app HTML block (e.g., table or invoice) at top-level document end
  useEffect(() => {
    if (!incomingAppendHtml || !editor) return;
    const clean = sanitizeCommandHtml(incomingAppendHtml.html);
    editor.commands.setContent(`${editor.getHTML()}${clean}`);
    extractHeadingsFromEditor(editor);
    setPlainTextSnapshot(editor.getText());
    onConsumeAppendHtml?.();
  }, [incomingAppendHtml, editor, onConsumeAppendHtml]);

  // Execute batch AI direct document commands
  useEffect(() => {
    if (!incomingCommands || incomingCommands.ops.length === 0 || !editor) return;
    let html = editor.getHTML();
    let changed = false;

    for (const op of incomingCommands.ops) {
      if (op.type === 'word_replace_text') {
        const res = applyWordReplaceText(html, op.find, op.replace, {
          replaceAll: op.replaceAll,
          caseSensitive: op.caseSensitive,
        });
        if (res.count > 0) {
          html = res.html;
          changed = true;
        }
      } else if (op.type === 'word_apply_redlines') {
        const res = applyWordTextRedlines(html, op.edits);
        if (res.appliedCount > 0) {
          html = res.html;
          changed = true;
        }
      } else if (op.type === 'word_replace_html') {
        html = sanitizeCommandHtml(op.html);
        if (op.title) {
          setTitle(op.title.endsWith('.docx') ? op.title : `${op.title}.docx`);
        }
        changed = true;
      } else if (op.type === 'word_append_html') {
        html = `${html}\n${sanitizeCommandHtml(op.html)}`;
        changed = true;
      } else if (op.type === 'word_set_header_footer') {
        if (op.headerText !== undefined) setHeaderText(op.headerText);
        if (op.footerText !== undefined) setFooterText(op.footerText);
        if (op.watermarkText !== undefined) setWatermarkText(op.watermarkText);
      } else if (op.type === 'word_format') {
        const chain = editor.chain().focus();
        if (op.format === 'bold') chain.toggleBold().run();
        else if (op.format === 'italic') chain.toggleItalic().run();
        else if (op.format === 'underline') chain.toggleUnderline().run();
        else if (op.format === 'h1') chain.toggleHeading({ level: 1 }).run();
        else if (op.format === 'h2') chain.toggleHeading({ level: 2 }).run();
        else if (op.format === 'bulletList') chain.toggleBulletList().run();
        else if (op.format === 'orderedList') chain.toggleOrderedList().run();
        else if (op.format === 'blockquote') chain.toggleBlockquote().run();
        else if (op.format === 'clear') chain.unsetAllMarks().clearNodes().run();
        html = editor.getHTML();
      } else if (op.type === 'word_command') {
        if (op.action === 'select_all') editor.chain().focus().selectAll().run();
        else if (op.action === 'undo') editor.chain().focus().undo().run();
        else if (op.action === 'redo') editor.chain().focus().redo().run();
        html = editor.getHTML();
      }
    }

    if (changed) {
      editor.commands.setContent(html);
    }
    extractHeadingsFromEditor(editor);
    setPlainTextSnapshot(editor.getText());
    onConsumeCommands?.();
  }, [incomingCommands, editor, onConsumeCommands]);

  const handleSaveSnapshot = (label?: string) => {
    if (!editor) return;
    const snap: WordSnapshotItem = {
      id: `snap-${Date.now()}`,
      label: label || `Версия ${snapshots.length + 1}`,
      createdAt: new Date().toLocaleTimeString('ru-RU', { hour: '2-digit', minute: '2-digit', second: '2-digit' }),
      html: editor.getHTML(),
      plainText: editor.getText(),
    };
    setSnapshots((prev) => [snap, ...prev].slice(0, 12));
    onNotify(`Снапшот «${snap.label}» сохранён в истории версий.`);
  };

  // Keyboard shortcuts (Ctrl+H Find & Replace, Ctrl+S Time-Travel Snapshot)
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'h') {
        e.preventDefault();
        setShowFindBar((v) => !v);
      } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 's') {
        if (editor?.isFocused) {
          e.preventDefault();
          handleSaveSnapshot();
        }
      }
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [editor, snapshots.length]);

  const stats = useMemo(() => computeWordReadability(plainTextSnapshot), [plainTextSnapshot]);

  const handleExportDocx = async () => {
    if (!editor) return;
    const cleanName = title.endsWith('.docx') ? title : `${title}.docx`;
    const blob = await buildRichDocxBlob(cleanName.replace(/\.docx$/i, ''), editor.getHTML());
    if (isNativeTauriRuntime()) {
      try {
        const savedPath = await saveNativeDocument(cleanName, new Uint8Array(await blob.arrayBuffer()));
        onNotify(`Сохранено на диск через Rust: ${savedPath}`);
        return;
      } catch {
        // Fallback to download
      }
    }
    triggerDownload(blob, cleanName);
    onNotify(`Экспортирован документ «${cleanName}» с сохранением форматирования и таблиц.`);
  };

  const handleExportHtml = () => {
    if (!editor) return;
    const cleanName = title.replace(/\.docx$/i, '') + '.html';
    const fullHtml = `<!doctype html><html lang="ru"><head><meta charset="utf-8"/><title>${title}</title><style>body{font-family:Segoe UI,Arial,sans-serif;max-width:820px;margin:32px auto;line-height:1.65;color:#1E2430}table{border-collapse:collapse;width:100%}th,td{border:1px solid #CBD5E1;padding:8px}th{background:#F1F5F9}</style></head><body>${editor.getHTML()}</body></html>`;
    triggerDownload(new Blob([fullHtml], { type: 'text/html;charset=utf-8' }), cleanName);
    onNotify(`Экспортирован HTML-документ «${cleanName}».`);
  };

  const handleExportMarkdown = () => {
    if (!editor) return;
    const cleanName = title.replace(/\.docx$/i, '') + '.md';
    const md = wordHtmlToMarkdown(editor.getHTML()) || htmlToMarkdown(editor.getHTML());
    triggerDownload(new Blob([md], { type: 'text/markdown;charset=utf-8' }), cleanName);
    onNotify(`Экспортирован Markdown-документ «${cleanName}» (Turndown).`);
  };

  const handleExportNativePdf = async () => {
    if (!editor) return;
    try {
      const cleanName = title.replace(/\.docx$/i, '') + '.pdf';
      const blob = await buildNativePdfBlob({
        title: title.replace(/\.docx$/i, ''),
        plainText: editor.getText(),
        watermark: watermarkText,
        footerText: footerText || 'OmniOffice (Rust + pdf-lib)',
      });
      triggerDownload(blob, cleanName);
      onNotify(`Создан и скачан нативный PDF «${cleanName}» (pdf-lib).`);
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Не удалось сформировать PDF.');
    }
  };

  const handleInsertSmartArt = async () => {
    if (!editor || !smartArtCode.trim()) return;
    try {
      const pngUrl = await renderMermaidToPngDataUrl(smartArtCode, 'word-smartart');
      editor.chain().focus().setImage({ src: pngUrl, alt: 'SmartArt диаграмма (Mermaid)' }).run();
      setShowSmartArtBar(false);
      onNotify('Диаграмма SmartArt (Mermaid) вставлена в документ Word.');
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Проверьте синтаксис Mermaid-схемы.');
    }
  };

  const handleInsertQrCode = async () => {
    if (!editor || !qrPayload.trim()) return;
    try {
      const qrDataUrl = await generateQrCodeDataUrl(qrPayload);
      editor
        .chain()
        .focus()
        .setImage({ src: qrDataUrl, alt: `QR: ${qrPayload.trim()}` })
        .run();
      setShowQrBar(false);
      onNotify(`QR-код для «${qrPayload.trim().slice(0, 40)}» вставлен в документ.`);
    } catch {
      onNotify('Не удалось сгенерировать QR-код.');
    }
  };

  const handleGeminiNeuralTts = async () => {
    if (!editor || isTtsLoading) return;
    const text = editor.getText().trim();
    if (!text) {
      onNotify('Документ пуст — нечего озвучивать.');
      return;
    }
    setIsTtsLoading(true);
    try {
      const res = await synthesizeGeminiSpeech({ text: text.slice(0, 1800), voice: 'Kore' });
      setTtsAudioUrl(res.audioDataUrl);
      onNotify('Готова нейроозвучка документа (Gemini 3.8 TTS).');
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Ошибка нейроозвучки Gemini TTS.');
    } finally {
      setIsTtsLoading(false);
    }
  };

  const handleImportFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file || !editor) return;
    try {
      const lower = file.name.toLowerCase();
      if (lower.endsWith('.docx')) {
        const html = sanitizeOfficeHtml(await parseDocxToRichHtml(await file.arrayBuffer()));
        editor.commands.setContent(html);
        setTitle(file.name);
        onNotify(`Импортирован документ Word «${file.name}» (Mammoth.js + DOMPurify).`);
      } else if (lower.endsWith('.pdf')) {
        const pdfParsed = await extractPdfTextToWordHtml(await file.arrayBuffer(), file.name);
        editor.commands.setContent(sanitizeOfficeHtml(pdfParsed.richHtml));
        setTitle(file.name.replace(/\.pdf$/i, '.docx'));
        onNotify(`Импортирован PDF «${file.name}» (${pdfParsed.pageCount} стр.) через Mozilla PDF.js.`);
      } else if (lower.endsWith('.md')) {
        const mdText = await file.text();
        editor.commands.setContent(sanitizeOfficeHtml(markdownToWordHtml(mdText)));
        setTitle(file.name.replace(/\.md$/i, '.docx'));
        onNotify(`Импортирован Markdown «${file.name}» с форматированием (marked + DOMPurify).`);
      } else if (lower.endsWith('.html') || lower.endsWith('.htm')) {
        const rawHtml = await file.text();
        editor.commands.setContent(sanitizeOfficeHtml(rawHtml));
        setTitle(file.name.replace(/\.html?$/i, '.docx'));
        onNotify(`Импортирован HTML «${file.name}» (защита DOMPurify).`);
      } else {
        const txt = await file.text();
        editor.commands.setContent(sanitizeOfficeHtml(plainTextToRichHtml(txt)));
        setTitle(file.name.replace(/\.(md|txt|html)$/i, '.docx'));
        onNotify(`Импортирован файл «${file.name}».`);
      }
      extractHeadingsFromEditor(editor);
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Не удалось открыть документ.');
    }
  };

  const handleOfflineOcrScan = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file || !editor) return;
    setIsOfflineOcrBusy(true);
    setOcrProgress(5);
    try {
      const res = await recognizeImageOfflineOcr(file, 'rus+eng', (pct) => setOcrProgress(pct));
      editor.chain().focus().insertContent(res.richHtml).run();
      extractHeadingsFromEditor(editor);
      onNotify(
        `Офлайн OCR (Tesseract.js): скан «${file.name}» распознан с точностью ${res.confidence}% и вставлен в Word.`
      );
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Не удалось выполнить офлайн OCR.');
    } finally {
      setIsOfflineOcrBusy(false);
      setOcrProgress(0);
    }
  };

  const handleExportPagePng = async () => {
    if (!paperSheetRef.current) return;
    try {
      const pngDataUrl = await captureElementToPngDataUrl(paperSheetRef.current, 2);
      const a = document.createElement('a');
      a.href = pngDataUrl;
      a.download = `${title.replace(/\.docx$/i, '')}_page.png`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      onNotify('HD-снимок страницы документа сохранён в .png (html-to-image).');
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Не удалось создать PNG-снимок страницы.');
    }
  };

  const handleInsertImageFile = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file || !editor) return;
    const reader = new FileReader();
    reader.onload = () => {
      if (typeof reader.result === 'string') {
        editor.chain().focus().setImage({ src: reader.result, alt: file.name }).run();
        onNotify(`Изображение «${file.name}» вставлено в документ.`);
      }
    };
    reader.readAsDataURL(file);
  };

  const handleInsertToc = () => {
    if (!editor) return;
    if (headings.length === 0) {
      onNotify('Сначала добавьте в документ заголовки H1–H3.');
      return;
    }
    const itemsHtml = headings
      .map((h) => `<li><p>${h.level > 1 ? '↳ ' : ''}<strong>${h.text}</strong></p></li>`)
      .join('');
    editor
      .chain()
      .focus()
      .insertContentAt(0, `<h2>Оглавление</h2><ol>${itemsHtml}</ol><hr/>`)
      .run();
    onNotify('В начало документа вставлено оглавление.');
  };

  const handleFindReplaceAll = () => {
    if (!editor || !findText.trim()) return;
    const currentHtml = editor.getHTML();
    const escaped = findText.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const regex = new RegExp(escaped, 'gi');
    const matches = currentHtml.match(regex)?.length ?? 0;
    if (matches === 0) {
      onNotify(`Совпадений для «${findText}» не найдено.`);
      return;
    }
    editor.commands.setContent(currentHtml.replace(regex, replaceText));
    onNotify(`Заменено совпадений: ${matches}.`);
  };

  const handleApplySmartQuotes = () => {
    if (!editor) return;
    let nextHtml = editor.getHTML().replace(/"([^"<>]+)"/g, '«$1»');
    if (autoCorrectEnabled) {
      nextHtml = nextHtml
        .replace(/\(c\)/gi, '©')
        .replace(/\(r\)/gi, '®')
        .replace(/\(tm\)/gi, '™')
        .replace(/--&gt;/g, '→')
        .replace(/&lt;--/g, '←')
        .replace(/\s--\s/g, ' — ')
        .replace(/!=/g, '≠')
        .replace(/&lt;=/g, '≤')
        .replace(/&gt;=/g, '≥');
    }
    editor.commands.setContent(nextHtml);
    onNotify('Применены типографика «ёлочки» и автозамена спецсимволов (©, ®, →, —, ≤, ≥).');
  };

  const handleSumWordTableColumn = () => {
    if (!editor) return;
    const sel = window.getSelection();
    const anchorNode = sel?.anchorNode;
    const cellEl =
      anchorNode instanceof Element
        ? anchorNode.closest('td, th')
        : anchorNode?.parentElement?.closest('td, th');
    const rowEl = cellEl?.closest('tr');
    const tableEl = cellEl?.closest('table');
    if (!cellEl || !rowEl || !tableEl) {
      onNotify('Поставьте курсор в ячейку таблицы Word для подсчёта суммы столбца.');
      return;
    }
    const colIdx = Array.from(rowEl.children).indexOf(cellEl);
    const allRows = Array.from(tableEl.querySelectorAll('tr'));
    const curRowIdx = allRows.indexOf(rowEl);
    let sum = 0;
    let count = 0;
    for (let r = 0; r < curRowIdx; r += 1) {
      const targetCell = allRows[r]?.children[colIdx];
      if (!targetCell) continue;
      const cleaned = (targetCell.textContent || '').replace(/[^\d.,-]/g, '').replace(',', '.');
      const num = Number(cleaned);
      if (cleaned && Number.isFinite(num)) {
        sum += num;
        count += 1;
      }
    }
    if (count === 0) {
      onNotify('Выше текущей ячейки в этом столбце не найдено числовых значений.');
      return;
    }
    const formatted = Number.isInteger(sum) ? sum.toLocaleString('ru-RU') : sum.toFixed(2);
    editor.chain().focus().insertContent(`<strong>${formatted}</strong>`).run();
    onNotify(`Σ Сумма столбца (${count} яч.): ${formatted}.`);
  };

  const handleInsertEquationIntoWord = () => {
    if (!editor || !equationLatex.trim()) return;
    const pretty = equationLatex
      .replace(/\\frac\{([^}]+)\}\{([^}]+)\}/g, '($1) / ($2)')
      .replace(/\\sqrt\{([^}]+)\}/g, '√($1)')
      .replace(/\\pm/g, '±')
      .replace(/\\sum_\{([^}]+)\}\^\{([^}]+)\}/g, '∑[$1..$2]')
      .replace(/\\int_\{([^}]+)\}\^\{([^}]+)\}/g, '∫[$1..$2]')
      .replace(/\\infty/g, '∞')
      .replace(/\\pi/g, 'π')
      .replace(/\\sigma/g, 'σ')
      .replace(/\\mu/g, 'μ')
      .replace(/\\cdot/g, '·')
      .replace(/\\times/g, '×')
      .replace(/\\leq/g, '≤')
      .replace(/\\geq/g, '≥')
      .replace(/\\neq/g, '≠');
    editor
      .chain()
      .focus()
      .insertContent(
        `<blockquote><p><strong>Формула (LaTeX / KaTeX):</strong> <code>${pretty}</code></p></blockquote>`
      )
      .run();
    setShowEquationBar(false);
    onNotify('Математическая формула вставлена в документ.');
  };

  const scrollToHeading = (headingIndex: number) => {
    const container = pageContainerRef.current;
    if (!container) return;
    const els = container.querySelectorAll('h1, h2, h3');
    const target = els[headingIndex];
    if (target) {
      target.scrollIntoView({ behavior: 'smooth', block: 'center' });
    }
  };

  const isInTable = editor?.isActive('table') ?? false;
  const pagePaddingClass =
    marginMode === 'narrow'
      ? 'px-5 py-6 sm:px-8 sm:py-8'
      : marginMode === 'wide'
        ? 'px-8 py-8 sm:px-20 sm:py-14'
        : 'px-6 py-7 sm:px-14 sm:py-11';
  const pageWidthClass = orientation === 'landscape' ? 'max-w-[1040px]' : 'max-w-[820px]';

  if (!editor) return null;

  return (
    <div className="omni-dark-surface flex flex-1 flex-col bg-[#F3F4F6] dark:bg-[#0F172A]">
      <input
        ref={fileInputRef}
        type="file"
        accept=".docx,.pdf,.md,.txt,.html"
        onChange={(e) => void handleImportFile(e)}
        className="hidden"
      />
      <input
        ref={imgInputRef}
        type="file"
        accept="image/*"
        onChange={handleInsertImageFile}
        className="hidden"
      />
      <input
        ref={ocrInputRef}
        type="file"
        accept="image/*"
        onChange={(e) => void handleOfflineOcrScan(e)}
        className="hidden"
      />

      {/* Reading mode / Focus mode exit strip */}
      {readingMode ? (
        <div className="no-print flex flex-wrap items-center justify-between gap-2 border-b border-[#D8DDE6] bg-white px-4 py-2 text-xs">
          <div className="flex items-center gap-2">
            <BookOpen className="h-4 w-4 text-[#185ABD]" />
            <span className="font-semibold text-[#185ABD]">Режим чтения · {title}</span>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <div className="inline-flex items-center gap-1 rounded border border-[#CBD5E1] bg-[#F8FAFC] px-1.5 py-0.5">
              <button
                type="button"
                onClick={() => setFontSizePt((s) => Math.max(12, s - 1))}
                className="rounded px-1.5 py-0.5 font-semibold text-[#334155] hover:bg-white"
              >
                A−
              </button>
              <span className="font-mono text-[11px] tabular-nums text-[#525C6E]">{fontSizePt} pt</span>
              <button
                type="button"
                onClick={() => setFontSizePt((s) => Math.min(22, s + 1))}
                className="rounded px-1.5 py-0.5 font-semibold text-[#334155] hover:bg-white"
              >
                A+
              </button>
            </div>
            <div className="inline-flex items-center gap-1">
              {(
                [
                  { id: 'white', label: 'Белая', bg: '#FFFFFF' },
                  { id: 'cream', label: 'Кремовая', bg: '#FAF6EE' },
                  { id: 'sepia', label: 'Сепия', bg: '#F4ECD8' },
                  { id: 'slate', label: 'Графит', bg: '#1E293B' },
                ] as const
              ).map((paper) => (
                <button
                  key={paper.id}
                  type="button"
                  onClick={() => setPageColor(paper.id)}
                  title={`Цвет страницы: ${paper.label}`}
                  className={`h-5 w-5 rounded-full border ${
                    pageColor === paper.id ? 'border-[#185ABD] ring-2 ring-[#185ABD]/40' : 'border-[#CBD5E1]'
                  }`}
                  style={{ backgroundColor: paper.bg }}
                />
              ))}
            </div>
            <button
              type="button"
              onClick={() => setReadingMode(false)}
              className="inline-flex items-center gap-1.5 rounded bg-[#185ABD] px-3 py-1 font-semibold text-white hover:bg-[#144A9C]"
            >
              <X className="h-3.5 w-3.5" />
              <span>Выйти из чтения</span>
            </button>
          </div>
        </div>
      ) : focusMode ? (
        <div className="no-print flex items-center justify-between border-b border-[#D8DDE6] bg-white px-4 py-2 text-xs">
          <span className="font-semibold text-[#185ABD]">Фокус-режим · {title}</span>
          <button
            type="button"
            onClick={() => setFocusMode(false)}
            className="inline-flex items-center gap-1.5 rounded bg-[#185ABD] px-3 py-1 font-semibold text-white hover:bg-[#144A9C]"
          >
            <X className="h-3.5 w-3.5" />
            <span>Выйти</span>
          </button>
        </div>
      ) : (
        <>
          {/* Authentic MS Word Ribbon Sub-Tabs */}
          <div
            className="no-print flex items-center gap-1 border-b border-[#E2E5EC] bg-[#F8FAFC] px-3 text-xs overflow-x-auto"
            role="tablist"
            aria-label="Вкладки ленты MS Office"
          >
            {(['Файл', 'Главная', 'Вставка', 'Макет', 'Рецензирование', 'Вид'] as const).map((tab) => {
              const active = ribbonTab === tab;
              return (
                <button
                  key={tab}
                  type="button"
                  role="tab"
                  aria-selected={active}
                  onClick={() => setRibbonTab(tab)}
                  className={`relative px-3 py-2 font-medium transition-colors whitespace-nowrap shrink-0 ${
                    active ? 'text-[#185ABD] font-semibold' : 'text-[#475569] hover:text-[#1E2430]'
                  }`}
                >
                  {tab}
                  {active && (
                    <span
                      className="absolute bottom-0 left-2 right-2 h-[2px] rounded-t bg-[#185ABD]"
                      aria-hidden="true"
                    />
                  )}
                </button>
              );
            })}
          </div>

          {/* Contextual MS Word Command Bar */}
          <div className="no-print flex flex-wrap items-center gap-1.5 border-b border-[#D8DDE6] bg-white px-3 py-1.5 text-xs">
            {ribbonTab === 'Файл' && (
              <>
                <label className="inline-flex items-center gap-1.5 text-[11px] text-[#525C6E]">
                  <span>Имя:</span>
                  <input
                    type="text"
                    value={title}
                    onChange={(e) => setTitle(e.target.value)}
                    aria-label="Имя документа Word"
                    className="w-44 rounded border border-[#CBD5E1] px-2 py-1 text-xs font-medium text-[#1E2430] focus:border-[#185ABD] focus:outline-none"
                  />
                </label>
                <div className="h-5 w-px bg-[#E2E5EC]" />
                <button
                  type="button"
                  onClick={() => fileInputRef.current?.click()}
                  className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#1E2430] hover:bg-[#F3F4F6] whitespace-nowrap shrink-0"
                  title="Открыть Word .docx, PDF (Mozilla PDF.js), Markdown .md или текст"
                >
                  <Upload className="h-3.5 w-3.5 text-[#185ABD]" />
                  <span>Открыть .docx / .pdf</span>
                </button>
                <button
                  type="button"
                  onClick={() => void handleExportDocx()}
                  className="inline-flex items-center gap-1.5 rounded bg-[#EFF6FF] px-2.5 py-1.5 font-semibold text-[#185ABD] hover:bg-[#DBEAFE] whitespace-nowrap shrink-0"
                >
                  <Download className="h-3.5 w-3.5" />
                  <span>Сохранить .docx</span>
                </button>
                <button
                  type="button"
                  onClick={handleExportHtml}
                  className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#334155] hover:bg-[#F3F4F6] whitespace-nowrap shrink-0"
                >
                  <FileCode2 className="h-3.5 w-3.5" />
                  <span>HTML</span>
                </button>
                <button
                  type="button"
                  onClick={handleExportMarkdown}
                  className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#334155] hover:bg-[#F3F4F6] whitespace-nowrap shrink-0"
                >
                  <FileDown className="h-3.5 w-3.5 text-[#185ABD]" />
                  <span>Markdown (.md)</span>
                </button>
                <button
                  type="button"
                  onClick={() => void handleExportNativePdf()}
                  className="inline-flex items-center gap-1.5 rounded bg-[#FEF2F2] px-2.5 py-1.5 font-semibold text-[#B91C1C] hover:bg-[#FEE2E2] whitespace-nowrap shrink-0"
                >
                  <FileText className="h-3.5 w-3.5" />
                  <span>Скачать .pdf</span>
                </button>
                <button
                  type="button"
                  onClick={() => void handleExportPagePng()}
                  className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#334155] hover:bg-[#F3F4F6] whitespace-nowrap shrink-0"
                  title="Сохранить текущую страницу в высоком качестве .png (2x)"
                >
                  <Camera className="h-3.5 w-3.5 text-[#185ABD]" />
                  <span>Снимок .png</span>
                </button>
                <button
                  type="button"
                  onClick={() => {
                    const snap = compressDocumentSnapshot(editor.getHTML());
                    const blob = new Blob([snap.payload], { type: 'text/plain;charset=utf-8' });
                    const url = URL.createObjectURL(blob);
                    const a = document.createElement('a');
                    a.href = url;
                    a.download = `${(title || 'OmniWord').replace(/\.[^.]+$/, '')}.omz`;
                    a.click();
                    URL.revokeObjectURL(url);
                    onNotify(
                      `Сжатый снимок .omz сохранён (LZ-String: экономия ${snap.ratioPercent}%, ${(snap.compressedBytes / 1024).toFixed(1)} КБ).`
                    );
                  }}
                  className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#334155] hover:bg-[#F3F4F6] whitespace-nowrap shrink-0"
                  title="Сохранить документ в ультра-компактном сжатом формате .omz (LZ-String)"
                >
                  <Archive className="h-3.5 w-3.5 text-[#107C41]" />
                  <span>Сжатый .omz</span>
                </button>
                <button
                  type="button"
                  disabled={isOfflineOcrBusy}
                  onClick={() => ocrInputRef.current?.click()}
                  className="inline-flex items-center gap-1.5 rounded border border-[#185ABD]/40 bg-[#EFF6FF] px-2.5 py-1.5 font-semibold text-[#185ABD] hover:bg-[#DBEAFE] whitespace-nowrap shrink-0 disabled:opacity-60"
                  title="100% локальное распознавание текста с фото или скана (Tesseract.js RUS+ENG)"
                >
                  <ScanText className="h-3.5 w-3.5" />
                  <span>{isOfflineOcrBusy ? `OCR ${ocrProgress}%...` : 'Офлайн OCR (скан)'}</span>
                </button>
                <button
                  type="button"
                  onClick={() => window.print()}
                  className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#334155] hover:bg-[#F3F4F6] whitespace-nowrap shrink-0"
                >
                  <Printer className="h-3.5 w-3.5" />
                  <span>Печать</span>
                </button>
                <div className="h-5 w-px bg-[#E2E5EC]" />
                <span className="text-[11px] text-[#525C6E]">Шаблоны:</span>
                {WORD_TEMPLATES.map((tpl) => (
                  <button
                    key={tpl.id}
                    type="button"
                    onClick={() => {
                      setTitle(tpl.title);
                      editor.commands.setContent(tpl.html);
                      extractHeadingsFromEditor(editor);
                      onNotify(`Применён шаблон «${tpl.label}».`);
                    }}
                    className="inline-flex items-center gap-1 rounded border border-[#E2E5EC] px-2 py-1 text-[11px] font-medium text-[#334155] hover:bg-[#F8FAFC] whitespace-nowrap shrink-0"
                  >
                    <FilePlus2 className="h-3 w-3 text-[#185ABD]" />
                    <span>{tpl.label}</span>
                  </button>
                ))}
              </>
            )}

            {ribbonTab === 'Главная' && (
              <>
                <div className="flex items-center gap-0.5 pr-1.5 border-r border-[#E2E5EC]">
                  <button
                    type="button"
                    onClick={() => editor.chain().focus().undo().run()}
                    disabled={!editor.can().undo()}
                    title="Отменить (Ctrl+Z)"
                    aria-label="Отменить"
                    className="rounded p-1.5 text-[#334155] hover:bg-[#F3F4F6] disabled:opacity-35"
                  >
                    <Undo2 className="h-3.5 w-3.5" />
                  </button>
                  <button
                    type="button"
                    onClick={() => editor.chain().focus().redo().run()}
                    disabled={!editor.can().redo()}
                    title="Повторить (Ctrl+Y)"
                    aria-label="Повторить"
                    className="rounded p-1.5 text-[#334155] hover:bg-[#F3F4F6] disabled:opacity-35"
                  >
                    <Redo2 className="h-3.5 w-3.5" />
                  </button>
                </div>

                <select
                  value={fontFamily}
                  onChange={(e) => {
                    const nextFont = e.target.value as typeof fontFamily;
                    setFontFamily(nextFont);
                    editor.chain().focus().setFontFamily(nextFont).run();
                  }}
                  aria-label="Шрифт документа"
                  className="rounded border border-[#CBD5E1] bg-white px-2 py-1 text-xs text-[#1E2430]"
                >
                  <option value="Manrope, sans-serif">Manrope</option>
                  <option value="Georgia, serif">Georgia</option>
                  <option value='"JetBrains Mono", monospace'>JetBrains Mono</option>
                </select>

                <select
                  value={fontSizePt}
                  onChange={(e) => setFontSizePt(Number(e.target.value))}
                  aria-label="Размер шрифта"
                  className="rounded border border-[#CBD5E1] bg-white px-1.5 py-1 font-mono text-xs text-[#1E2430]"
                >
                  {[12, 13, 14, 15, 16, 18, 20].map((sz) => (
                    <option key={sz} value={sz}>
                      {sz} pt
                    </option>
                  ))}
                </select>

                <div className="flex items-center gap-0.5 px-1.5 border-x border-[#E2E5EC]">
                  <button
                    type="button"
                    onClick={() => editor.chain().focus().toggleHeading({ level: 1 }).run()}
                    aria-pressed={editor.isActive('heading', { level: 1 })}
                    title="Заголовок 1"
                    className={`rounded p-1.5 ${editor.isActive('heading', { level: 1 }) ? 'bg-[#EFF6FF] text-[#185ABD]' : 'text-[#334155] hover:bg-[#F3F4F6]'}`}
                  >
                    <Heading1 className="h-3.5 w-3.5" />
                  </button>
                  <button
                    type="button"
                    onClick={() => editor.chain().focus().toggleHeading({ level: 2 }).run()}
                    aria-pressed={editor.isActive('heading', { level: 2 })}
                    title="Заголовок 2"
                    className={`rounded p-1.5 ${editor.isActive('heading', { level: 2 }) ? 'bg-[#EFF6FF] text-[#185ABD]' : 'text-[#334155] hover:bg-[#F3F4F6]'}`}
                  >
                    <Heading2 className="h-3.5 w-3.5" />
                  </button>
                  <button
                    type="button"
                    onClick={() => editor.chain().focus().toggleHeading({ level: 3 }).run()}
                    aria-pressed={editor.isActive('heading', { level: 3 })}
                    title="Заголовок 3"
                    className={`rounded p-1.5 ${editor.isActive('heading', { level: 3 }) ? 'bg-[#EFF6FF] text-[#185ABD]' : 'text-[#334155] hover:bg-[#F3F4F6]'}`}
                  >
                    <Heading3 className="h-3.5 w-3.5" />
                  </button>
                </div>

                <div className="flex items-center gap-0.5 pr-1.5 border-r border-[#E2E5EC]">
                  <button
                    type="button"
                    onClick={() => editor.chain().focus().toggleBold().run()}
                    aria-pressed={editor.isActive('bold')}
                    title="Полужирный (Ctrl+B)"
                    className={`rounded p-1.5 ${editor.isActive('bold') ? 'bg-[#EFF6FF] text-[#185ABD]' : 'text-[#334155] hover:bg-[#F3F4F6]'}`}
                  >
                    <Bold className="h-3.5 w-3.5" />
                  </button>
                  <button
                    type="button"
                    onClick={() => editor.chain().focus().toggleItalic().run()}
                    aria-pressed={editor.isActive('italic')}
                    title="Курсив (Ctrl+I)"
                    className={`rounded p-1.5 ${editor.isActive('italic') ? 'bg-[#EFF6FF] text-[#185ABD]' : 'text-[#334155] hover:bg-[#F3F4F6]'}`}
                  >
                    <Italic className="h-3.5 w-3.5" />
                  </button>
                  <button
                    type="button"
                    onClick={() => editor.chain().focus().toggleUnderline().run()}
                    aria-pressed={editor.isActive('underline')}
                    title="Подчёркнутый (Ctrl+U)"
                    className={`rounded p-1.5 ${editor.isActive('underline') ? 'bg-[#EFF6FF] text-[#185ABD]' : 'text-[#334155] hover:bg-[#F3F4F6]'}`}
                  >
                    <UnderlineIcon className="h-3.5 w-3.5" />
                  </button>
                  <button
                    type="button"
                    onClick={() => editor.chain().focus().toggleStrike().run()}
                    aria-pressed={editor.isActive('strike')}
                    title="Зачёркнутый"
                    className={`rounded p-1.5 ${editor.isActive('strike') ? 'bg-[#EFF6FF] text-[#185ABD]' : 'text-[#334155] hover:bg-[#F3F4F6]'}`}
                  >
                    <Strikethrough className="h-3.5 w-3.5" />
                  </button>
                  <button
                    type="button"
                    onClick={() => editor.chain().focus().toggleSuperscript().run()}
                    aria-pressed={editor.isActive('superscript')}
                    title="Надстрочный индекс (x²)"
                    className={`rounded p-1.5 ${editor.isActive('superscript') ? 'bg-[#EFF6FF] text-[#185ABD]' : 'text-[#334155] hover:bg-[#F3F4F6]'}`}
                  >
                    <SuperscriptIcon className="h-3.5 w-3.5" />
                  </button>
                  <button
                    type="button"
                    onClick={() => editor.chain().focus().toggleSubscript().run()}
                    aria-pressed={editor.isActive('subscript')}
                    title="Подстрочный индекс (H₂O)"
                    className={`rounded p-1.5 ${editor.isActive('subscript') ? 'bg-[#EFF6FF] text-[#185ABD]' : 'text-[#334155] hover:bg-[#F3F4F6]'}`}
                  >
                    <SubscriptIcon className="h-3.5 w-3.5" />
                  </button>
                  <button
                    type="button"
                    onClick={() => editor.chain().focus().toggleHighlight({ color: '#FEF08A' }).run()}
                    aria-pressed={editor.isActive('highlight')}
                    title="Маркер выделения"
                    className={`rounded p-1.5 ${editor.isActive('highlight') ? 'bg-[#FEF9C3] text-[#854D0E]' : 'text-[#334155] hover:bg-[#F3F4F6]'}`}
                  >
                    <Highlighter className="h-3.5 w-3.5" />
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      if (formatPainterMarks) {
                        setFormatPainterMarks(null);
                        onNotify('Формат по образцу отключён.');
                        return;
                      }
                      const ts = editor.getAttributes('textStyle') as { color?: string };
                      const hl = editor.getAttributes('highlight') as { color?: string };
                      setFormatPainterMarks({
                        bold: editor.isActive('bold'),
                        italic: editor.isActive('italic'),
                        underline: editor.isActive('underline'),
                        strike: editor.isActive('strike'),
                        superscript: editor.isActive('superscript'),
                        subscript: editor.isActive('subscript'),
                        color: ts?.color,
                        highlight: hl?.color,
                      });
                      onNotify('Формат захвачен — выделите целевой текст для применения.');
                    }}
                    aria-pressed={Boolean(formatPainterMarks)}
                    title="Формат по образцу"
                    className={`rounded p-1.5 ${
                      formatPainterMarks
                        ? 'bg-[#FEF3C7] text-[#B45309] ring-1 ring-[#F59E0B]'
                        : 'text-[#334155] hover:bg-[#F3F4F6]'
                    }`}
                  >
                    <Paintbrush className="h-3.5 w-3.5" />
                  </button>
                </div>

                {/* Inline Text Color Swatches */}
                <div className="flex items-center gap-1 pr-1.5 border-r border-[#E2E5EC]">
                  {TEXT_COLORS.map((hex) => (
                    <button
                      key={hex}
                      type="button"
                      onClick={() => editor.chain().focus().setColor(hex).run()}
                      title={`Цвет текста ${hex}`}
                      aria-label={`Цвет текста ${hex}`}
                      className="h-4 w-4 rounded-full border border-[#CBD5E1] transition-transform hover:scale-110"
                      style={{ backgroundColor: hex }}
                    />
                  ))}
                </div>

                {/* Alignment */}
                <div className="flex items-center gap-0.5 pr-1.5 border-r border-[#E2E5EC]">
                  <button
                    type="button"
                    onClick={() => editor.chain().focus().setTextAlign('left').run()}
                    title="По левому краю"
                    className={`rounded p-1.5 ${editor.isActive({ textAlign: 'left' }) ? 'bg-[#EFF6FF] text-[#185ABD]' : 'text-[#334155] hover:bg-[#F3F4F6]'}`}
                  >
                    <AlignLeft className="h-3.5 w-3.5" />
                  </button>
                  <button
                    type="button"
                    onClick={() => editor.chain().focus().setTextAlign('center').run()}
                    title="По центру"
                    className={`rounded p-1.5 ${editor.isActive({ textAlign: 'center' }) ? 'bg-[#EFF6FF] text-[#185ABD]' : 'text-[#334155] hover:bg-[#F3F4F6]'}`}
                  >
                    <AlignCenter className="h-3.5 w-3.5" />
                  </button>
                  <button
                    type="button"
                    onClick={() => editor.chain().focus().setTextAlign('right').run()}
                    title="По правому краю"
                    className={`rounded p-1.5 ${editor.isActive({ textAlign: 'right' }) ? 'bg-[#EFF6FF] text-[#185ABD]' : 'text-[#334155] hover:bg-[#F3F4F6]'}`}
                  >
                    <AlignRight className="h-3.5 w-3.5" />
                  </button>
                  <button
                    type="button"
                    onClick={() => editor.chain().focus().setTextAlign('justify').run()}
                    title="По ширине"
                    className={`rounded p-1.5 ${editor.isActive({ textAlign: 'justify' }) ? 'bg-[#EFF6FF] text-[#185ABD]' : 'text-[#334155] hover:bg-[#F3F4F6]'}`}
                  >
                    <AlignJustify className="h-3.5 w-3.5" />
                  </button>
                </div>

                {/* Lists & Quote */}
                <div className="flex items-center gap-0.5 pr-1.5 border-r border-[#E2E5EC]">
                  <button
                    type="button"
                    onClick={() => editor.chain().focus().toggleBulletList().run()}
                    aria-pressed={editor.isActive('bulletList')}
                    title="Маркированный список"
                    className={`rounded p-1.5 ${editor.isActive('bulletList') ? 'bg-[#EFF6FF] text-[#185ABD]' : 'text-[#334155] hover:bg-[#F3F4F6]'}`}
                  >
                    <List className="h-3.5 w-3.5" />
                  </button>
                  <button
                    type="button"
                    onClick={() => editor.chain().focus().toggleOrderedList().run()}
                    aria-pressed={editor.isActive('orderedList')}
                    title="Нумерованный список"
                    className={`rounded p-1.5 ${editor.isActive('orderedList') ? 'bg-[#EFF6FF] text-[#185ABD]' : 'text-[#334155] hover:bg-[#F3F4F6]'}`}
                  >
                    <ListOrdered className="h-3.5 w-3.5" />
                  </button>
                  <button
                    type="button"
                    onClick={() => editor.chain().focus().toggleTaskList().run()}
                    aria-pressed={editor.isActive('taskList')}
                    title="Чек-лист задач"
                    className={`rounded p-1.5 ${editor.isActive('taskList') ? 'bg-[#EFF6FF] text-[#185ABD]' : 'text-[#334155] hover:bg-[#F3F4F6]'}`}
                  >
                    <CheckSquare className="h-3.5 w-3.5" />
                  </button>
                  <button
                    type="button"
                    onClick={() => editor.chain().focus().toggleBlockquote().run()}
                    aria-pressed={editor.isActive('blockquote')}
                    title="Цитата"
                    className={`rounded p-1.5 ${editor.isActive('blockquote') ? 'bg-[#EFF6FF] text-[#185ABD]' : 'text-[#334155] hover:bg-[#F3F4F6]'}`}
                  >
                    <Quote className="h-3.5 w-3.5" />
                  </button>
                  <button
                    type="button"
                    onClick={() => editor.chain().focus().unsetAllMarks().clearNodes().run()}
                    title="Очистить форматирование"
                    className="rounded p-1.5 text-[#334155] hover:bg-[#F3F4F6]"
                  >
                    <Eraser className="h-3.5 w-3.5" />
                  </button>
                </div>

                <button
                  type="button"
                  onClick={() => setShowFindBar((v) => !v)}
                  className={`inline-flex items-center gap-1 rounded px-2 py-1 font-medium whitespace-nowrap shrink-0 ${
                    showFindBar ? 'bg-[#EFF6FF] text-[#185ABD]' : 'text-[#334155] hover:bg-[#F3F4F6]'
                  }`}
                >
                  <Search className="h-3.5 w-3.5" />
                  <span>Найти</span>
                </button>

                <button
                  type="button"
                  onClick={() => void handleExportDocx()}
                  className="ml-auto inline-flex items-center gap-1.5 rounded bg-[#EFF6FF] px-2.5 py-1.5 font-semibold text-[#185ABD] hover:bg-[#DBEAFE] whitespace-nowrap shrink-0"
                >
                  <Download className="h-3.5 w-3.5" />
                  <span>Экспорт .docx</span>
                </button>
              </>
            )}

            {ribbonTab === 'Вставка' && (
              <>
                <button
                  type="button"
                  onClick={() =>
                    editor
                      .chain()
                      .focus()
                      .insertTable({ rows: 3, cols: 3, withHeaderRow: true })
                      .run()
                  }
                  className="inline-flex items-center gap-1.5 rounded bg-[#EFF6FF] px-2.5 py-1.5 font-semibold text-[#185ABD] hover:bg-[#DBEAFE] whitespace-nowrap shrink-0"
                >
                  <TableIcon className="h-3.5 w-3.5" />
                  <span>Таблица 3×3</span>
                </button>

                {isInTable && (
                  <div className="flex items-center gap-1 px-2 border-x border-[#E2E5EC]">
                    <button
                      type="button"
                      onClick={() => editor.chain().focus().addRowAfter().run()}
                      className="inline-flex items-center gap-1 rounded px-2 py-1 font-medium text-[#334155] hover:bg-[#F3F4F6] whitespace-nowrap"
                    >
                      <Rows className="h-3.5 w-3.5" />
                      <span>+ Строка</span>
                    </button>
                    <button
                      type="button"
                      onClick={() => editor.chain().focus().addColumnAfter().run()}
                      className="inline-flex items-center gap-1 rounded px-2 py-1 font-medium text-[#334155] hover:bg-[#F3F4F6] whitespace-nowrap"
                    >
                      <Columns className="h-3.5 w-3.5" />
                      <span>+ Столбец</span>
                    </button>
                    <button
                      type="button"
                      onClick={handleSumWordTableColumn}
                      title="Вычислить сумму числовых ячеек выше в этом столбце таблицы"
                      className="inline-flex items-center gap-1 rounded bg-[#ECFDF5] px-2 py-1 font-semibold text-[#107C41] hover:bg-[#D1FAE5] whitespace-nowrap"
                    >
                      <Sigma className="h-3.5 w-3.5" />
                      <span>Сумма столбца</span>
                    </button>
                    <button
                      type="button"
                      onClick={() => editor.chain().focus().deleteTable().run()}
                      className="inline-flex items-center gap-1 rounded px-2 py-1 font-medium text-[#B91C1C] hover:bg-[#FEF2F2] whitespace-nowrap"
                    >
                      <Trash2 className="h-3.5 w-3.5" />
                      <span>Удалить таблицу</span>
                    </button>
                  </div>
                )}

                <button
                  type="button"
                  onClick={() => imgInputRef.current?.click()}
                  className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#334155] hover:bg-[#F3F4F6] whitespace-nowrap shrink-0"
                >
                  <ImagePlus className="h-3.5 w-3.5 text-[#185ABD]" />
                  <span>Изображение</span>
                </button>

                <button
                  type="button"
                  onClick={() => setShowLinkInput((v) => !v)}
                  className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#334155] hover:bg-[#F3F4F6] whitespace-nowrap shrink-0"
                >
                  <Link2 className="h-3.5 w-3.5 text-[#185ABD]" />
                  <span>Ссылка</span>
                </button>

                <button
                  type="button"
                  onClick={() => editor.chain().focus().setHorizontalRule().run()}
                  className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#334155] hover:bg-[#F3F4F6] whitespace-nowrap shrink-0"
                >
                  <Minus className="h-3.5 w-3.5" />
                  <span>Разделитель</span>
                </button>

                <button
                  type="button"
                  onClick={() =>
                    editor
                      .chain()
                      .focus()
                      .insertContent(new Date().toLocaleDateString('ru-RU'))
                      .run()
                  }
                  className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#334155] hover:bg-[#F3F4F6] whitespace-nowrap shrink-0"
                >
                  <Calendar className="h-3.5 w-3.5" />
                  <span>Дата</span>
                </button>

                <button
                  type="button"
                  onClick={handleInsertToc}
                  className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#185ABD] hover:bg-[#EFF6FF] whitespace-nowrap shrink-0"
                >
                  <ListTree className="h-3.5 w-3.5" />
                  <span>Оглавление (TOC)</span>
                </button>

                <button
                  type="button"
                  onClick={() => setShowSymbols((v) => !v)}
                  className={`inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium whitespace-nowrap shrink-0 ${
                    showSymbols ? 'bg-[#EFF6FF] text-[#185ABD] font-semibold' : 'text-[#334155] hover:bg-[#F3F4F6]'
                  }`}
                >
                  <Sparkles className="h-3.5 w-3.5 text-[#185ABD]" />
                  <span>Спецсимволы</span>
                </button>

                <button
                  type="button"
                  onClick={() => {
                    editor
                      .chain()
                      .focus()
                      .insertContent('<hr/><p><em>— Разрыв страницы —</em></p>')
                      .run();
                    onNotify('Вставлен разрыв страницы.');
                  }}
                  className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#334155] hover:bg-[#F3F4F6] whitespace-nowrap shrink-0"
                >
                  <Scissors className="h-3.5 w-3.5" />
                  <span>Разрыв страницы</span>
                </button>

                <button
                  type="button"
                  onClick={() => {
                    editor
                      .chain()
                      .focus()
                      .insertContent(
                        '<table><tbody><tr><th>Исполнитель</th><th>Заказчик</th></tr><tr><td>Подпись: _______________<br/>Дата: ' +
                          new Date().toLocaleDateString('ru-RU') +
                          '</td><td>Подпись: _______________<br/>М.П.</td></tr></tbody></table>'
                      )
                      .run();
                    onNotify('Вставлен блок подписей и реквизитов.');
                  }}
                  className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#334155] hover:bg-[#F3F4F6] whitespace-nowrap shrink-0"
                >
                  <FileSignature className="h-3.5 w-3.5 text-[#185ABD]" />
                  <span>Блок подписи</span>
                </button>
                <button
                  type="button"
                  onClick={() => {
                    const idx = footnoteCounter;
                    setFootnoteCounter((n) => n + 1);
                    const supDigits = ['⁰', '¹', '²', '³', '⁴', '⁵', '⁶', '⁷', '⁸', '⁹'];
                    const supMark = String(idx)
                      .split('')
                      .map((d) => supDigits[Number(d)] || d)
                      .join('');
                    editor
                      .chain()
                      .focus()
                      .insertContent(` ${supMark} `)
                      .run();
                    const endPos = editor.state.doc.content.size;
                    editor
                      .chain()
                      .insertContentAt(
                        endPos,
                        `<p><em>${supMark} Примечание / ссылка на источник (отредактируйте текст сноски).</em></p>`
                      )
                      .run();
                    onNotify(`Добавлена пронумерованная сноска [${idx}].`);
                  }}
                  className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#334155] hover:bg-[#F3F4F6] whitespace-nowrap shrink-0"
                >
                  <Braces className="h-3.5 w-3.5 text-[#185ABD]" />
                  <span>Сноска [{footnoteCounter}]</span>
                </button>
                <button
                  type="button"
                  onClick={() => setShowEquationBar((v) => !v)}
                  aria-pressed={showEquationBar}
                  className={`inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium whitespace-nowrap shrink-0 ${
                    showEquationBar ? 'bg-[#EFF6FF] text-[#185ABD] font-semibold' : 'text-[#334155] hover:bg-[#F3F4F6]'
                  }`}
                >
                  <Sigma className="h-3.5 w-3.5 text-[#185ABD]" />
                  <span>Уравнение (KaTeX)</span>
                </button>
                <button
                  type="button"
                  onClick={() => setShowSmartArtBar((v) => !v)}
                  aria-pressed={showSmartArtBar}
                  className={`inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium whitespace-nowrap shrink-0 ${
                    showSmartArtBar ? 'bg-[#EFF6FF] text-[#185ABD] font-semibold' : 'text-[#334155] hover:bg-[#F3F4F6]'
                  }`}
                >
                  <Network className="h-3.5 w-3.5 text-[#185ABD]" />
                  <span>SmartArt (Mermaid)</span>
                </button>
                <button
                  type="button"
                  onClick={() => setShowQrBar((v) => !v)}
                  aria-pressed={showQrBar}
                  className={`inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium whitespace-nowrap shrink-0 ${
                    showQrBar ? 'bg-[#EFF6FF] text-[#185ABD] font-semibold' : 'text-[#334155] hover:bg-[#F3F4F6]'
                  }`}
                >
                  <QrCode className="h-3.5 w-3.5 text-[#185ABD]" />
                  <span>QR-код</span>
                </button>
                <button
                  type="button"
                  onClick={() => setShowBarcodeBar((v) => !v)}
                  aria-pressed={showBarcodeBar}
                  className={`inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium whitespace-nowrap shrink-0 ${
                    showBarcodeBar ? 'bg-[#EFF6FF] text-[#185ABD] font-semibold' : 'text-[#334155] hover:bg-[#F3F4F6]'
                  }`}
                >
                  <Barcode className="h-3.5 w-3.5 text-[#185ABD]" />
                  <span>Штрихкод</span>
                </button>
                <button
                  type="button"
                  onClick={() => setSignatureModalOpen(true)}
                  className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#334155] hover:bg-[#F3F4F6] whitespace-nowrap shrink-0"
                  title="Нарисовать живую рукописную подпись пером (Signature Pad)"
                >
                  <PenTool className="h-3.5 w-3.5 text-[#185ABD]" />
                  <span>Подпись (перо)</span>
                </button>
                <button
                  type="button"
                  onClick={() => setShowWordCasBar((v) => !v)}
                  aria-pressed={showWordCasBar}
                  className={`inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium whitespace-nowrap shrink-0 ${
                    showWordCasBar ? 'bg-[#EFF6FF] text-[#185ABD] font-semibold' : 'text-[#334155] hover:bg-[#F3F4F6]'
                  }`}
                  title="Научный калькулятор CAS, матрицы, производные и единицы измерения (Math.js)"
                >
                  <Calculator className="h-3.5 w-3.5 text-[#185ABD]" />
                  <span>CAS Математика</span>
                </button>
                <button
                  type="button"
                  onClick={() => setShowCodeBar((v) => !v)}
                  aria-pressed={showCodeBar}
                  className={`inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium whitespace-nowrap shrink-0 ${
                    showCodeBar ? 'bg-[#0F172A] text-white font-semibold' : 'text-[#334155] hover:bg-[#F3F4F6]'
                  }`}
                  title="Вставить блок кода с подсветкой синтаксиса (Highlight.js)"
                >
                  <Code2 className="h-3.5 w-3.5" />
                  <span>Код (Highlight.js)</span>
                </button>
                <button
                  type="button"
                  onClick={() => setShowSlashBar((v) => !v)}
                  aria-pressed={showSlashBar}
                  className={`inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium whitespace-nowrap shrink-0 ${
                    showSlashBar ? 'bg-[#EFF6FF] text-[#185ABD] font-semibold' : 'text-[#334155] hover:bg-[#F3F4F6]'
                  }`}
                >
                  <FilePlus2 className="h-3.5 w-3.5 text-[#185ABD]" />
                  <span>Блоки /</span>
                </button>
              </>
            )}

            {ribbonTab === 'Макет' && (
              <>
                <span className="text-[11px] text-[#525C6E]">Ориентация:</span>
                {(['portrait', 'landscape'] as const).map((o) => (
                  <button
                    key={o}
                    type="button"
                    onClick={() => setOrientation(o)}
                    className={`rounded px-2.5 py-1 font-medium ${
                      orientation === o ? 'bg-[#EFF6FF] text-[#185ABD] font-semibold' : 'text-[#334155] hover:bg-[#F3F4F6]'
                    }`}
                  >
                    {o === 'portrait' ? 'Книжная' : 'Альбомная'}
                  </button>
                ))}
                <div className="h-5 w-px bg-[#E2E5EC]" />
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
                    onClick={() => setMarginMode(m.id)}
                    className={`rounded px-2 py-1 font-medium ${
                      marginMode === m.id ? 'bg-[#EFF6FF] text-[#185ABD] font-semibold' : 'text-[#334155] hover:bg-[#F3F4F6]'
                    }`}
                  >
                    {m.label}
                  </button>
                ))}
                <div className="h-5 w-px bg-[#E2E5EC]" />
                <span className="text-[11px] text-[#525C6E]">Интервал:</span>
                {[1.25, 1.5, 1.65, 2.0].map((lh) => (
                  <button
                    key={lh}
                    type="button"
                    onClick={() => setLineHeight(lh)}
                    className={`rounded px-2 py-1 font-mono text-[11px] ${
                      lineHeight === lh ? 'bg-[#EFF6FF] text-[#185ABD] font-semibold' : 'text-[#334155] hover:bg-[#F3F4F6]'
                    }`}
                  >
                    {lh}
                  </button>
                ))}
                <div className="h-5 w-px bg-[#E2E5EC]" />
                <span className="text-[11px] text-[#525C6E]">Колонки:</span>
                {([1, 2] as const).map((cnt) => (
                  <button
                    key={cnt}
                    type="button"
                    onClick={() => setColumnsCount(cnt)}
                    className={`rounded px-2 py-1 text-[11px] font-medium ${
                      columnsCount === cnt ? 'bg-[#EFF6FF] text-[#185ABD] font-semibold' : 'text-[#334155] hover:bg-[#F3F4F6]'
                    }`}
                  >
                    {cnt === 1 ? '1 колонка' : '2 колонки'}
                  </button>
                ))}
                <div className="h-5 w-px bg-[#E2E5EC]" />
                <span className="inline-flex items-center gap-1 text-[11px] text-[#525C6E]">
                  <Stamp className="h-3.5 w-3.5 text-[#185ABD]" /> Подложка:
                </span>
                {(['', 'ЧЕРНОВИК', 'КОНФИДЕНЦИАЛЬНО', 'УТВЕРЖДЕНО'] as const).map((wm) => (
                  <button
                    key={wm || 'none'}
                    type="button"
                    onClick={() => setWatermarkText(wm)}
                    className={`rounded px-2 py-1 text-[11px] font-medium ${
                      watermarkText === wm ? 'bg-[#EFF6FF] text-[#185ABD] font-semibold' : 'text-[#334155] hover:bg-[#F3F4F6]'
                    }`}
                  >
                    {wm || 'Нет'}
                  </button>
                ))}
                <input
                  type="text"
                  value={watermarkText}
                  onChange={(e) => setWatermarkText(e.target.value)}
                  placeholder="Своя подложка..."
                  aria-label="Текст водяного знака"
                  className="w-28 rounded border border-[#CBD5E1] px-2 py-1 text-xs"
                />
                <div className="h-5 w-px bg-[#E2E5EC]" />
                <span className="text-[11px] text-[#525C6E]">Цвет листа:</span>
                {(
                  [
                    { id: 'white', label: 'Белая', bg: '#FFFFFF' },
                    { id: 'cream', label: 'Кремовая', bg: '#FAF6EE' },
                    { id: 'sepia', label: 'Сепия', bg: '#F4ECD8' },
                    { id: 'slate', label: 'Графит', bg: '#1E293B' },
                  ] as const
                ).map((paper) => (
                  <button
                    key={paper.id}
                    type="button"
                    onClick={() => setPageColor(paper.id)}
                    aria-pressed={pageColor === paper.id}
                    className={`inline-flex items-center gap-1 rounded px-2 py-1 text-[11px] font-medium ${
                      pageColor === paper.id
                        ? 'bg-[#EFF6FF] text-[#185ABD] font-semibold'
                        : 'text-[#334155] hover:bg-[#F3F4F6]'
                    }`}
                  >
                    <span
                      className="h-3 w-3 rounded-full border border-[#CBD5E1]"
                      style={{ backgroundColor: paper.bg }}
                    />
                    <span>{paper.label}</span>
                  </button>
                ))}
                <div className="h-5 w-px bg-[#E2E5EC]" />
                <span className="text-[11px] text-[#525C6E]">Рамка:</span>
                {(
                  [
                    { id: 'none', label: 'Нет' },
                    { id: 'thin', label: 'Тонкая' },
                    { id: 'double', label: 'Двойная' },
                  ] as const
                ).map((b) => (
                  <button
                    key={b.id}
                    type="button"
                    onClick={() => setPageBorder(b.id)}
                    aria-pressed={pageBorder === b.id}
                    className={`rounded px-2 py-1 text-[11px] font-medium ${
                      pageBorder === b.id
                        ? 'bg-[#EFF6FF] text-[#185ABD] font-semibold'
                        : 'text-[#334155] hover:bg-[#F3F4F6]'
                    }`}
                  >
                    {b.label}
                  </button>
                ))}
                <button
                  type="button"
                  onClick={() => setDropCapEnabled((v) => !v)}
                  aria-pressed={dropCapEnabled}
                  className={`inline-flex items-center gap-1 rounded px-2 py-1 text-[11px] font-medium ${
                    dropCapEnabled ? 'bg-[#EFF6FF] text-[#185ABD] font-semibold' : 'text-[#334155] hover:bg-[#F3F4F6]'
                  }`}
                >
                  <Type className="h-3.5 w-3.5" />
                  <span>Буквица</span>
                </button>
                <button
                  type="button"
                  onClick={() => setShowLineNumbers((v) => !v)}
                  aria-pressed={showLineNumbers}
                  className={`inline-flex items-center gap-1 rounded px-2 py-1 text-[11px] font-medium ${
                    showLineNumbers ? 'bg-[#EFF6FF] text-[#185ABD] font-semibold' : 'text-[#334155] hover:bg-[#F3F4F6]'
                  }`}
                >
                  <Hash className="h-3.5 w-3.5" />
                  <span>Номера строк</span>
                </button>
                <div className="h-5 w-px bg-[#E2E5EC]" />
                <input
                  type="text"
                  value={headerText}
                  onChange={(e) => setHeaderText(e.target.value)}
                  placeholder="Верхний колонтитул..."
                  aria-label="Верхний колонтитул"
                  className="w-36 rounded border border-[#CBD5E1] px-2 py-1 text-xs"
                />
                <input
                  type="text"
                  value={footerText}
                  onChange={(e) => setFooterText(e.target.value)}
                  placeholder="Нижний колонтитул..."
                  aria-label="Нижний колонтитул"
                  className="w-40 rounded border border-[#CBD5E1] px-2 py-1 text-xs"
                />
              </>
            )}

            {ribbonTab === 'Рецензирование' && (
              <>
                <button
                  type="button"
                  onClick={() => setShowComments((v) => !v)}
                  aria-pressed={showComments}
                  className={`inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium ${
                    showComments ? 'bg-[#EFF6FF] text-[#185ABD] font-semibold' : 'text-[#334155] hover:bg-[#F3F4F6]'
                  }`}
                >
                  <MessageSquare className="h-3.5 w-3.5" />
                  <span>Комментарии ({comments.filter((c) => !c.resolved).length})</span>
                </button>
                <button
                  type="button"
                  onClick={() => handleSaveSnapshot()}
                  className="inline-flex items-center gap-1.5 rounded bg-[#EFF6FF] px-2.5 py-1.5 font-semibold text-[#185ABD] hover:bg-[#DBEAFE]"
                >
                  <History className="h-3.5 w-3.5" />
                  <span>Сохранить версию (Ctrl+S)</span>
                </button>
                <button
                  type="button"
                  onClick={() => setShowVersions((v) => !v)}
                  aria-pressed={showVersions}
                  className={`inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium ${
                    showVersions ? 'bg-[#EFF6FF] text-[#185ABD] font-semibold' : 'text-[#334155] hover:bg-[#F3F4F6]'
                  }`}
                >
                  <History className="h-3.5 w-3.5" />
                  <span>История и Diff ({snapshots.length})</span>
                </button>
                <button
                  type="button"
                  onClick={() => setWordProModalOpen(true)}
                  className="inline-flex items-center gap-1.5 rounded border border-[#185ABD]/40 bg-[#EFF6FF] px-2.5 py-1.5 font-semibold text-[#185ABD] hover:bg-[#DBEAFE] whitespace-nowrap shrink-0"
                  title="Контроль правок, сноски, колонтитулы A4 и корректор RU/EN"
                >
                  <BookOpen className="h-3.5 w-3.5" />
                  <span>Word Pro (Правки · Сноски)</span>
                </button>
                <button
                  type="button"
                  onClick={() => {
                    if (isDictating) {
                      speechRecRef.current?.stop();
                      setIsDictating(false);
                      onNotify('Голосовой ввод остановлен.');
                      return;
                    }
                    const win = window as unknown as {
                      SpeechRecognition?: new () => {
                        lang: string;
                        continuous: boolean;
                        interimResults: boolean;
                        onresult: ((ev: { results: ArrayLike<ArrayLike<{ transcript: string }>> }) => void) | null;
                        onerror: (() => void) | null;
                        onend: (() => void) | null;
                        start: () => void;
                        stop: () => void;
                      };
                      webkitSpeechRecognition?: new () => {
                        lang: string;
                        continuous: boolean;
                        interimResults: boolean;
                        onresult: ((ev: { results: ArrayLike<ArrayLike<{ transcript: string }>> }) => void) | null;
                        onerror: (() => void) | null;
                        onend: (() => void) | null;
                        start: () => void;
                        stop: () => void;
                      };
                    };
                    const SpeechCtor = win.SpeechRecognition || win.webkitSpeechRecognition;
                    if (!SpeechCtor) {
                      onNotify('Голосовой ввод поддерживается в Chrome / Edge и нативной сборке Windows/Android.');
                      return;
                    }
                    const rec = new SpeechCtor();
                    rec.lang = 'ru-RU';
                    rec.continuous = true;
                    rec.interimResults = false;
                    rec.onresult = (ev) => {
                      const lastIdx = ev.results.length - 1;
                      const spoken = ev.results[lastIdx]?.[0]?.transcript?.trim();
                      if (spoken) {
                        editor.chain().focus().insertContent(`${spoken} `).run();
                      }
                    };
                    rec.onerror = () => setIsDictating(false);
                    rec.onend = () => setIsDictating(false);
                    speechRecRef.current = rec;
                    rec.start();
                    setIsDictating(true);
                    onNotify('Голосовой ввод активен (ru-RU) — диктуйте текст.');
                  }}
                  className={`inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium ${
                    isDictating
                      ? 'bg-[#DC2626] text-white font-semibold'
                      : 'text-[#334155] hover:bg-[#F3F4F6]'
                  }`}
                >
                  {isDictating ? <MicOff className="h-3.5 w-3.5" /> : <Mic className="h-3.5 w-3.5" />}
                  <span>{isDictating ? 'Стоп диктовки' : 'Диктовка'}</span>
                </button>
                <button
                  type="button"
                  onClick={() => {
                    if (typeof window === 'undefined' || !('speechSynthesis' in window)) {
                      onNotify('Синтез речи недоступен в этом браузере.');
                      return;
                    }
                    if (isSpeaking) {
                      window.speechSynthesis.cancel();
                      setIsSpeaking(false);
                      return;
                    }
                    const textToRead = editor.getText().trim();
                    if (!textToRead) return;
                    window.speechSynthesis.cancel();
                    const utter = new SpeechSynthesisUtterance(textToRead.slice(0, 4000));
                    utter.lang = 'ru-RU';
                    utter.onend = () => setIsSpeaking(false);
                    utter.onerror = () => setIsSpeaking(false);
                    setIsSpeaking(true);
                    window.speechSynthesis.speak(utter);
                    onNotify('Озвучивание документа запущено.');
                  }}
                  className={`inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium ${
                    isSpeaking
                      ? 'bg-[#185ABD] text-white font-semibold'
                      : 'text-[#334155] hover:bg-[#F3F4F6]'
                  }`}
                >
                  {isSpeaking ? <VolumeX className="h-3.5 w-3.5" /> : <Volume2 className="h-3.5 w-3.5" />}
                  <span>{isSpeaking ? 'Стоп озвучки' : 'Озвучить'}</span>
                </button>
                <button
                  type="button"
                  onClick={() => void handleGeminiNeuralTts()}
                  disabled={isTtsLoading}
                  className="inline-flex items-center gap-1.5 rounded bg-[#EFF6FF] px-2.5 py-1.5 font-semibold text-[#185ABD] hover:bg-[#DBEAFE] disabled:opacity-55 whitespace-nowrap"
                >
                  <Sparkles className="h-3.5 w-3.5" />
                  <span>{isTtsLoading ? 'Синтез речи...' : 'Озвучка ИИ (Gemini TTS)'}</span>
                </button>
                <button
                  type="button"
                  onClick={() => {
                    if (!redlineBaseline && snapshots[0]?.plainText) {
                      setRedlineBaseline(snapshots[0].plainText);
                    } else if (!redlineBaseline) {
                      setRedlineBaseline(editor.getText());
                    }
                    setShowRedlineBar((v) => !v);
                  }}
                  aria-pressed={showRedlineBar}
                  className={`inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium whitespace-nowrap ${
                    showRedlineBar ? 'bg-[#EFF6FF] text-[#185ABD] font-semibold' : 'text-[#334155] hover:bg-[#F3F4F6]'
                  }`}
                >
                  <GitCompareArrows className="h-3.5 w-3.5 text-[#185ABD]" />
                  <span>Сравнить (Redline)</span>
                </button>
                <button
                  type="button"
                  onClick={() => setShowMailMerge((v) => !v)}
                  aria-pressed={showMailMerge}
                  className={`inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium whitespace-nowrap ${
                    showMailMerge ? 'bg-[#EFF6FF] text-[#185ABD] font-semibold' : 'text-[#334155] hover:bg-[#F3F4F6]'
                  }`}
                >
                  <Braces className="h-3.5 w-3.5 text-[#185ABD]" />
                  <span>Рассылка (Mail Merge)</span>
                </button>
                <button
                  type="button"
                  onClick={() => setAutoCorrectEnabled((v) => !v)}
                  aria-pressed={autoCorrectEnabled}
                  title="Автозамена спецсимволов (c)→©, -->→→, !=→≠, <=→≤ при типографике"
                  className={`inline-flex items-center gap-1 rounded px-2 py-1.5 font-medium ${
                    autoCorrectEnabled ? 'bg-[#EFF6FF] text-[#185ABD] font-semibold' : 'text-[#334155] hover:bg-[#F3F4F6]'
                  }`}
                >
                  <Wand2 className="h-3.5 w-3.5" />
                  <span>Автозамена</span>
                </button>
                <button
                  type="button"
                  onClick={handleApplySmartQuotes}
                  className="rounded border border-[#CBD5E1] bg-[#F8FAFC] px-2.5 py-1.5 font-medium text-[#334155] hover:bg-[#F1F5F9]"
                >
                  Типографика «ёлочки»
                </button>
                <div className="h-5 w-px bg-[#E2E5EC]" />
                <button
                  type="button"
                  onClick={() => {
                    const { from, to } = editor.state.selection;
                    if (from === to) {
                      editor.chain().focus().setColor('#15803D').setUnderline().insertContent(' [новая правка] ').run();
                    } else {
                      editor.chain().focus().setColor('#15803D').setUnderline().run();
                    }
                    onNotify('Отмечено как вставка правки (зелёное подчёркивание).');
                  }}
                  title="Пометить выделенный текст как предлагаемую вставку"
                  className="rounded border border-[#BBF7D0] bg-[#F0FDF4] px-2 py-1 text-[11px] font-semibold text-[#15803D] hover:bg-[#DCFCE7] whitespace-nowrap"
                >
                  + Правка
                </button>
                <button
                  type="button"
                  onClick={() => {
                    const { from, to } = editor.state.selection;
                    if (from === to) {
                      onNotify('Выделите фрагмент текста для пометки на удаление.');
                      return;
                    }
                    editor.chain().focus().setColor('#DC2626').setStrike().run();
                    onNotify('Фрагмент помечен на удаление (красное зачёркивание).');
                  }}
                  title="Пометить выделенный текст как предлагаемое удаление"
                  className="rounded border border-[#FECACA] bg-[#FEF2F2] px-2 py-1 text-[11px] font-semibold text-[#DC2626] hover:bg-[#FEE2E2] whitespace-nowrap"
                >
                  − Удаление
                </button>
                <button
                  type="button"
                  onClick={() => {
                    const doc = new DOMParser().parseFromString(editor.getHTML(), 'text/html');
                    let acceptedCount = 0;
                    // Remove red strikethrough deletions
                    doc.querySelectorAll('s, del').forEach((el) => {
                      const htmlStr = el.outerHTML.toLowerCase();
                      if (htmlStr.includes('#dc2626') || htmlStr.includes('220, 38, 38') || el.closest('[style*="dc2626"], [style*="220, 38, 38"]')) {
                        el.remove();
                        acceptedCount += 1;
                      }
                    });
                    // Finalize green tracked insertions (strip green color & underline)
                    doc.querySelectorAll('span[style*="15803d"], span[style*="21, 128, 61"]').forEach((el) => {
                      const parentU = el.closest('u');
                      const txt = el.textContent || '';
                      if (parentU) {
                        parentU.replaceWith(doc.createTextNode(txt));
                      } else {
                        el.replaceWith(doc.createTextNode(txt));
                      }
                      acceptedCount += 1;
                    });
                    editor.commands.setContent(doc.body.innerHTML);
                    extractHeadingsFromEditor(editor);
                    setPlainTextSnapshot(editor.getText());
                    onNotify(
                      acceptedCount > 0
                        ? `Приняты все исправления в документе (${acceptedCount}).`
                        : 'Активных исправлений для принятия не найдено.'
                    );
                  }}
                  className="rounded bg-[#185ABD] px-2 py-1 text-[11px] font-semibold text-white hover:bg-[#144A9C] whitespace-nowrap"
                >
                  Принять правки
                </button>
                <button
                  type="button"
                  onClick={() => {
                    const { from, to } = editor.state.selection;
                    if (from === to) {
                      onNotify('Выделите текст, чтобы переключить регистр (АА / аа / Аа).');
                      return;
                    }
                    const sel = editor.state.doc.textBetween(from, to, ' ');
                    const nextText =
                      sel === sel.toUpperCase()
                        ? sel.toLowerCase()
                        : sel === sel.toLowerCase()
                          ? sel.charAt(0).toUpperCase() + sel.slice(1).toLowerCase()
                          : sel.toUpperCase();
                    editor.chain().focus().insertContentAt({ from, to }, nextText).run();
                    onNotify('Регистр выделенного текста переключён.');
                  }}
                  title="Переключить регистр выделенного текста (АА / аа / Аа)"
                  className="rounded border border-[#CBD5E1] bg-white px-2 py-1 font-mono text-[11px] font-semibold text-[#334155] hover:bg-[#F1F5F9]"
                >
                  Аа
                </button>
                <div className="ml-auto hidden sm:flex items-center gap-2 font-mono text-[11px] tabular-nums text-[#525C6E]">
                  <span>Слов: {stats.words}</span>
                  <span>·</span>
                  <span>Уник.: {stats.uniqueWords}</span>
                  <span>·</span>
                  <span>~{stats.readingMinutes} мин чтения</span>
                </div>
              </>
            )}

            {ribbonTab === 'Вид' && (
              <>
                <button
                  type="button"
                  onClick={() => setShowOutline((v) => !v)}
                  aria-pressed={showOutline}
                  className={`inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium ${
                    showOutline ? 'bg-[#EFF6FF] text-[#185ABD] font-semibold' : 'text-[#334155] hover:bg-[#F3F4F6]'
                  }`}
                >
                  <ListTree className="h-3.5 w-3.5" />
                  <span>Навигация ({headings.length})</span>
                </button>
                <button
                  type="button"
                  onClick={() => setShowRuler((v) => !v)}
                  aria-pressed={showRuler}
                  className={`inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium ${
                    showRuler ? 'bg-[#EFF6FF] text-[#185ABD] font-semibold' : 'text-[#334155] hover:bg-[#F3F4F6]'
                  }`}
                >
                  <Ruler className="h-3.5 w-3.5" />
                  <span>Линейка</span>
                </button>
                <button
                  type="button"
                  onClick={() => setReadOnly((v) => !v)}
                  aria-pressed={readOnly}
                  className={`inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium ${
                    readOnly ? 'bg-[#EFF6FF] text-[#185ABD] font-semibold' : 'text-[#334155] hover:bg-[#F3F4F6]'
                  }`}
                >
                  <Eye className="h-3.5 w-3.5" />
                  <span>{readOnly ? 'Только чтение' : 'Режим правки'}</span>
                </button>
                <button
                  type="button"
                  onClick={() => setReadingMode(true)}
                  className="inline-flex items-center gap-1.5 rounded bg-[#EFF6FF] px-2.5 py-1.5 font-semibold text-[#185ABD] hover:bg-[#DBEAFE]"
                >
                  <BookOpen className="h-3.5 w-3.5" />
                  <span>Режим чтения</span>
                </button>
                <button
                  type="button"
                  onClick={() => setFocusMode(true)}
                  className="inline-flex items-center gap-1.5 rounded px-2.5 py-1.5 font-medium text-[#334155] hover:bg-[#F3F4F6]"
                >
                  <Maximize2 className="h-3.5 w-3.5" />
                  <span>Фокус-режим</span>
                </button>
                <div className="h-5 w-px bg-[#E2E5EC]" />
                <span className="text-[11px] text-[#525C6E]">Масштаб:</span>
                {[85, 100, 115, 130].map((z) => (
                  <button
                    key={z}
                    type="button"
                    onClick={() => setZoom(z)}
                    className={`rounded px-2 py-1 font-mono text-[11px] ${
                      zoom === z ? 'bg-[#EFF6FF] text-[#185ABD] font-semibold' : 'text-[#334155] hover:bg-[#F3F4F6]'
                    }`}
                  >
                    {z}%
                  </button>
                ))}
              </>
            )}
          </div>

          {/* Inline Link Input Popover (zero window.prompt) */}
          {showLinkInput && (
            <div className="no-print flex flex-wrap items-center gap-2 border-b border-[#BFDBFE] bg-[#EFF6FF] px-4 py-2 text-xs">
              <span className="font-semibold text-[#185ABD]">Вставить ссылку:</span>
              <input
                type="url"
                value={linkUrlDraft}
                onChange={(e) => setLinkUrlDraft(e.target.value)}
                placeholder="https://example.com"
                className="w-64 rounded border border-[#93C5FD] bg-white px-2.5 py-1 text-xs"
              />
              <button
                type="button"
                onClick={() => {
                  if (linkUrlDraft.trim()) {
                    editor.chain().focus().setLink({ href: linkUrlDraft.trim() }).run();
                    setShowLinkInput(false);
                  }
                }}
                className="rounded bg-[#185ABD] px-3 py-1 font-semibold text-white hover:bg-[#144A9C]"
              >
                Применить
              </button>
              <button
                type="button"
                onClick={() => {
                  editor.chain().focus().unsetLink().run();
                  setShowLinkInput(false);
                }}
                className="rounded border border-[#CBD5E1] bg-white px-2.5 py-1 text-[#334155]"
              >
                Убрать ссылку
              </button>
              <button
                type="button"
                onClick={() => setShowLinkInput(false)}
                aria-label="Закрыть панель ссылки"
                className="ml-auto rounded p-1 text-[#525C6E] hover:bg-white"
              >
                <X className="h-3.5 w-3.5" />
              </button>
            </div>
          )}

          {/* Inline Special Symbols Bar */}
          {showSymbols && (
            <div className="no-print flex flex-wrap items-center gap-1 border-b border-[#BFDBFE] bg-[#F8FAFC] px-4 py-2 text-xs">
              <span className="mr-1 font-semibold text-[#185ABD]">Спецсимволы:</span>
              {SPECIAL_SYMBOLS.map((sym) => (
                <button
                  key={sym}
                  type="button"
                  onClick={() => editor.chain().focus().insertContent(sym).run()}
                  className="h-7 min-w-7 rounded border border-[#CBD5E1] bg-white px-1.5 font-mono text-xs hover:border-[#185ABD] hover:bg-[#EFF6FF]"
                >
                  {sym}
                </button>
              ))}
              <button
                type="button"
                onClick={() => setShowSymbols(false)}
                aria-label="Закрыть панель спецсимволов"
                className="ml-auto rounded p-1 text-[#525C6E] hover:bg-[#E2E5EC]"
              >
                <X className="h-3.5 w-3.5" />
              </button>
            </div>
          )}

          {/* Inline MS Word Mail Merge Studio (Handlebars + PapaParse Batch .docx ZIP) */}
          {showMailMerge && (() => {
            const parsedCsv = parseCsvAuto(mailMergeCsv);
            return (
              <div className="no-print border-b border-[#BFDBFE] bg-[#EFF6FF] px-4 py-3 text-xs space-y-2.5">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div className="flex flex-wrap items-center gap-2">
                    <span className="font-semibold text-[#185ABD]">
                      Слияние и пакетная рассылка (Handlebars + PapaParse):
                    </span>
                    {Object.entries(mergeFields).map(([key, val]) => (
                      <div
                        key={key}
                        className="inline-flex items-center gap-1 rounded border border-[#93C5FD] bg-white px-1.5 py-0.5"
                      >
                        <button
                          type="button"
                          onClick={() => editor.chain().focus().insertContent(`{{${key}}}`).run()}
                          title={`Вставить тег {{${key}}} в текст`}
                          className="font-mono text-[11px] font-semibold text-[#185ABD] hover:underline"
                        >
                          {`{{${key}}}`}
                        </button>
                        <span>=</span>
                        <input
                          type="text"
                          value={val}
                          onChange={(e) =>
                            setMergeFields((prev) => ({ ...prev, [key]: e.target.value }))
                          }
                          className="w-24 bg-transparent text-[11px] text-[#1E2430] focus:outline-none"
                        />
                      </div>
                    ))}
                  </div>
                  <button
                    type="button"
                    onClick={() => setShowMailMerge(false)}
                    aria-label="Закрыть рассылку"
                    className="rounded p-1 text-[#525C6E] hover:bg-white"
                  >
                    <X className="h-3.5 w-3.5" />
                  </button>
                </div>

                <div className="flex flex-wrap items-center gap-1.5">
                  <button
                    type="button"
                    onClick={() => {
                      const rendered = renderMailMergeDocument(editor.getHTML(), mergeFields);
                      editor.commands.setContent(rendered);
                      extractHeadingsFromEditor(editor);
                      setPlainTextSnapshot(editor.getText());
                      onNotify('Поля Handlebars {{...}} подставлены в текущий документ.');
                    }}
                    className="rounded bg-[#185ABD] px-2.5 py-1 font-semibold text-white hover:bg-[#144A9C]"
                  >
                    Подставить в документ
                  </button>
                  <div className="inline-flex items-center gap-1 border-l border-[#93C5FD] pl-2">
                    <input
                      type="text"
                      value={newMergeKey}
                      onChange={(e) => setNewMergeKey(e.target.value)}
                      placeholder="Поле"
                      className="w-24 rounded border border-[#93C5FD] bg-white px-1.5 py-0.5 text-[11px]"
                    />
                    <input
                      type="text"
                      value={newMergeVal}
                      onChange={(e) => setNewMergeVal(e.target.value)}
                      placeholder="Значение"
                      className="w-24 rounded border border-[#93C5FD] bg-white px-1.5 py-0.5 text-[11px]"
                    />
                    <button
                      type="button"
                      onClick={() => {
                        const k = newMergeKey.trim();
                        if (!k) return;
                        setMergeFields((prev) => ({ ...prev, [k]: newMergeVal.trim() || '—' }));
                        setNewMergeKey('');
                        setNewMergeVal('');
                        onNotify(`Добавлено поле слияния {{${k}}}.`);
                      }}
                      className="rounded border border-[#185ABD] bg-white px-2 py-0.5 text-[11px] font-semibold text-[#185ABD] hover:bg-[#DBEAFE]"
                    >
                      + Поле
                    </button>
                  </div>
                </div>

                {/* Batch CSV Mail Merge (Handlebars -> ZIP of .docx) */}
                <div className="rounded border border-[#BFDBFE] bg-white p-2.5 space-y-2">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div className="flex flex-wrap items-center gap-1.5">
                      <span className="font-semibold text-[#1E2430]">
                        База получателей CSV ({parsedCsv.records.length} шт.):
                      </span>
                      {parsedCsv.headers.map((h) => (
                        <button
                          key={h}
                          type="button"
                          onClick={() => editor.chain().focus().insertContent(`{{${h}}}`).run()}
                          className="rounded border border-[#BFDBFE] bg-[#EFF6FF] px-1.5 py-0.5 font-mono text-[10px] font-semibold text-[#185ABD] hover:bg-[#DBEAFE]"
                          title={`Вставить тег {{${h}}} в шаблон документа`}
                        >
                          {`+ {{${h}}}`}
                        </button>
                      ))}
                    </div>
                    <button
                      type="button"
                      disabled={isBatchMerging || parsedCsv.records.length === 0}
                      onClick={async () => {
                        setIsBatchMerging(true);
                        try {
                          const res = await buildMailMergeZipBlob(
                            title.replace(/\.docx$/i, ''),
                            editor.getHTML(),
                            parsedCsv.records
                          );
                          triggerDownload(res.blob, `${title.replace(/\.docx$/i, '')}_MailMerge_${res.count}.zip`);
                          onNotify(`Пакетная рассылка готова: ${res.count} персональных .docx в одном ZIP.`);
                        } catch (err) {
                          onNotify(err instanceof Error ? err.message : 'Ошибка пакетного слияния.');
                        } finally {
                          setIsBatchMerging(false);
                        }
                      }}
                      className="inline-flex items-center gap-1 rounded bg-[#107C41] px-3 py-1 font-semibold text-white hover:bg-[#0D6535] disabled:opacity-50"
                    >
                      <Download className="h-3.5 w-3.5" />
                      <span>
                        {isBatchMerging
                          ? 'Генерация .docx...'
                          : `Пакет .docx (${parsedCsv.records.length} шт. в ZIP)`}
                      </span>
                    </button>
                  </div>
                  <textarea
                    rows={3}
                    value={mailMergeCsv}
                    onChange={(e) => setMailMergeCsv(e.target.value)}
                    aria-label="Таблица получателей CSV для Mail Merge"
                    className="w-full rounded border border-[#CBD5E1] bg-[#F8FAFC] p-2 font-mono text-[11px] text-[#1E2430] focus:border-[#185ABD] focus:outline-none"
                  />
                </div>
              </div>
            );
          })()}

          {/* Inline Find & Replace Bar */}
          {showFindBar && (
            <div className="no-print flex flex-wrap items-center gap-2 border-b border-[#E2E5EC] bg-[#F8FAFC] px-4 py-2 text-xs">
              <input
                type="text"
                value={findText}
                onChange={(e) => setFindText(e.target.value)}
                placeholder="Найти в документе..."
                className="w-48 rounded border border-[#CBD5E1] bg-white px-2.5 py-1 text-xs"
              />
              <input
                type="text"
                value={replaceText}
                onChange={(e) => setReplaceText(e.target.value)}
                placeholder="Заменить на..."
                className="w-48 rounded border border-[#CBD5E1] bg-white px-2.5 py-1 text-xs"
              />
              <button
                type="button"
                onClick={handleFindReplaceAll}
                className="rounded bg-[#185ABD] px-3 py-1 font-semibold text-white hover:bg-[#144A9C]"
              >
                Заменить всё
              </button>
              <button
                type="button"
                onClick={() => setShowFindBar(false)}
                aria-label="Закрыть поиск"
                className="ml-auto rounded p-1 text-[#525C6E] hover:bg-[#E2E5EC]"
              >
                <X className="h-3.5 w-3.5" />
              </button>
            </div>
          )}

          {/* SmartArt (Mermaid Open-Source Donor) Builder Bar */}
          {showSmartArtBar && (
            <div className="no-print border-b border-[#E2E5EC] bg-[#F8FAFC] px-4 py-3 text-xs space-y-2.5">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div className="flex flex-wrap items-center gap-1.5">
                  <span className="font-semibold text-[#185ABD]">SmartArt-диаграмма (Mermaid):</span>
                  {MERMAID_SMARTART_PRESETS.map((preset) => (
                    <button
                      key={preset.id}
                      type="button"
                      onClick={() => setSmartArtCode(preset.code)}
                      className="rounded border border-[#CBD5E1] bg-white px-2 py-0.5 text-[11px] font-medium text-[#334155] hover:border-[#185ABD] hover:text-[#185ABD]"
                    >
                      {preset.label}
                    </button>
                  ))}
                </div>
                <button
                  type="button"
                  onClick={() => setShowSmartArtBar(false)}
                  aria-label="Закрыть SmartArt"
                  className="rounded p-1 text-[#525C6E] hover:bg-[#E2E5EC]"
                >
                  <X className="h-3.5 w-3.5" />
                </button>
              </div>
              <div className="grid grid-cols-1 gap-3 md:grid-cols-2">
                <div className="space-y-1.5">
                  <textarea
                    value={smartArtCode}
                    onChange={(e) => setSmartArtCode(e.target.value)}
                    rows={6}
                    aria-label="Код диаграммы Mermaid SmartArt"
                    className="w-full rounded border border-[#CBD5E1] bg-white p-2 font-mono text-[11px] text-[#1E2430] focus:border-[#185ABD] focus:outline-none"
                  />
                  <button
                    type="button"
                    onClick={() => void handleInsertSmartArt()}
                    className="inline-flex items-center gap-1.5 rounded bg-[#185ABD] px-3 py-1.5 font-semibold text-white hover:bg-[#144A9C]"
                  >
                    <Network className="h-3.5 w-3.5" />
                    <span>Вставить диаграмму в Word</span>
                  </button>
                </div>
                <MermaidDiagram code={smartArtCode} />
              </div>
            </div>
          )}

          {/* QR Code Builder Bar */}
          {showQrBar && (
            <div className="no-print flex flex-wrap items-center gap-2 border-b border-[#E2E5EC] bg-[#F8FAFC] px-4 py-2 text-xs">
              <QrCode className="h-4 w-4 text-[#185ABD]" />
              <span className="font-semibold text-[#1E2430]">QR-код (ссылка / контакты / реквизиты):</span>
              <input
                type="text"
                value={qrPayload}
                onChange={(e) => setQrPayload(e.target.value)}
                placeholder="https://... или текст"
                className="w-64 rounded border border-[#CBD5E1] bg-white px-2.5 py-1 text-xs"
              />
              <button
                type="button"
                onClick={() => void handleInsertQrCode()}
                className="rounded bg-[#185ABD] px-3 py-1 font-semibold text-white hover:bg-[#144A9C]"
              >
                Вставить QR в документ
              </button>
              <button
                type="button"
                onClick={() => setShowQrBar(false)}
                aria-label="Закрыть QR-код"
                className="ml-auto rounded p-1 text-[#525C6E] hover:bg-[#E2E5EC]"
              >
                <X className="h-3.5 w-3.5" />
              </button>
            </div>
          )}

          {/* Gemini Neural TTS Player Strip */}
          {ttsAudioUrl && (
            <div className="no-print flex flex-wrap items-center gap-3 border-b border-[#BFDBFE] bg-[#EFF6FF] px-4 py-2 text-xs">
              <span className="font-semibold text-[#185ABD]">Нейроозвучка Gemini 3.8 TTS:</span>
              <audio controls autoPlay src={ttsAudioUrl} className="h-8 max-w-xs" />
              <a
                href={ttsAudioUrl}
                download={`${title.replace(/\.docx$/i, '')}_tts.wav`}
                className="rounded border border-[#185ABD] bg-white px-2.5 py-1 text-[11px] font-semibold text-[#185ABD] hover:bg-[#DBEAFE]"
              >
                Скачать .wav
              </a>
              <button
                type="button"
                onClick={() => setTtsAudioUrl(null)}
                aria-label="Закрыть плеер озвучки"
                className="ml-auto rounded p-1 text-[#185ABD] hover:bg-[#DBEAFE]"
              >
                <X className="h-3.5 w-3.5" />
              </button>
            </div>
          )}

          {/* MS Word Redline Document Comparison (word-level diff) */}
          {showRedlineBar && (() => {
            const diffResult = computeWordRedlineDiff(redlineBaseline, editor.getText());
            return (
              <div className="no-print border-b border-[#E2E5EC] bg-[#F8FAFC] px-4 py-3 text-xs space-y-2.5">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div className="flex flex-wrap items-center gap-2">
                    <span className="font-semibold text-[#185ABD]">Сравнение редакций (Redline Diff):</span>
                    <span className="font-mono text-[11px] text-[#15803D]">+{diffResult.addedWords} слов</span>
                    <span className="font-mono text-[11px] text-[#DC2626]">−{diffResult.removedWords} слов</span>
                    <button
                      type="button"
                      onClick={() => {
                        setRedlineBaseline(editor.getText());
                        onNotify('Текущий текст зафиксирован как базовая редакция для сравнения.');
                      }}
                      className="rounded border border-[#CBD5E1] bg-white px-2 py-0.5 text-[11px] font-medium text-[#334155] hover:bg-[#F1F5F9]"
                    >
                      Зафиксировать текущий как эталон
                    </button>
                  </div>
                  <button
                    type="button"
                    onClick={() => setShowRedlineBar(false)}
                    aria-label="Закрыть сравнение"
                    className="rounded p-1 text-[#525C6E] hover:bg-[#E2E5EC]"
                  >
                    <X className="h-3.5 w-3.5" />
                  </button>
                </div>
                <div className="grid grid-cols-1 gap-3 md:grid-cols-2">
                  <textarea
                    value={redlineBaseline}
                    onChange={(e) => setRedlineBaseline(e.target.value)}
                    rows={4}
                    placeholder="Вставьте исходную версию документа для пословного сравнения..."
                    className="w-full rounded border border-[#CBD5E1] bg-white p-2 text-xs text-[#1E2430]"
                  />
                  <div className="max-h-32 overflow-y-auto rounded border border-[#CBD5E1] bg-white p-2.5 leading-relaxed">
                    {diffResult.parts.map((part, idx) =>
                      part.added ? (
                        <ins key={idx} className="bg-[#DCFCE7] text-[#166534] no-underline px-0.5 rounded">
                          {part.value}
                        </ins>
                      ) : part.removed ? (
                        <del key={idx} className="bg-[#FEE2E2] text-[#991B1B] px-0.5 rounded">
                          {part.value}
                        </del>
                      ) : (
                        <span key={idx}>{part.value}</span>
                      )
                    )}
                  </div>
                </div>
              </div>
            );
          })()}

          {/* Inline Barcode Generator Bar (JsBarcode) */}
          {showBarcodeBar && (
            <div className="no-print flex flex-wrap items-center gap-2 border-b border-[#E2E5EC] bg-[#F8FAFC] px-4 py-2 text-xs">
              <span className="font-semibold text-[#185ABD]">Штрихкод (JsBarcode):</span>
              <select
                value={barcodeFormat}
                onChange={(e) => setBarcodeFormat(e.target.value as BarcodeFormatType)}
                aria-label="Стандарт штрихкода"
                className="rounded border border-[#CBD5E1] bg-white px-2 py-1 text-xs"
              >
                <option value="CODE128">CODE128 (универсальный)</option>
                <option value="EAN13">EAN13 (12–13 цифр)</option>
                <option value="CODE39">CODE39 (склад)</option>
                <option value="ITF14">ITF14 (14 цифр)</option>
              </select>
              <input
                type="text"
                value={barcodeValue}
                onChange={(e) => setBarcodeValue(e.target.value)}
                placeholder="Артикул, номер накладной или EAN..."
                className="min-w-[200px] flex-1 rounded border border-[#CBD5E1] bg-white px-2.5 py-1 font-mono text-xs"
              />
              <button
                type="button"
                onClick={() => {
                  try {
                    const dataUrl = generateBarcodeDataUrl(barcodeValue, barcodeFormat);
                    editor
                      .chain()
                      .focus()
                      .setImage({ src: dataUrl, alt: `Штрихкод ${barcodeValue}` })
                      .run();
                    setShowBarcodeBar(false);
                    onNotify(`Штрихкод (${barcodeFormat}) вставлен в документ.`);
                  } catch (err) {
                    onNotify(
                      err instanceof Error
                        ? `Неверный формат значения для ${barcodeFormat}: ${err.message}`
                        : 'Проверьте длину кода для выбранного стандарта.'
                    );
                  }
                }}
                className="rounded bg-[#185ABD] px-3 py-1 font-semibold text-white hover:bg-[#144A9C]"
              >
                Вставить в Word
              </button>
              <button
                type="button"
                onClick={() => setShowBarcodeBar(false)}
                aria-label="Закрыть генератор штрихкодов"
                className="rounded p-1 text-[#525C6E] hover:bg-[#E2E5EC]"
              >
                <X className="h-3.5 w-3.5" />
              </button>
            </div>
          )}

          {/* Inline Math.js CAS Scientific Solver Bar */}
          {showWordCasBar && (() => {
            const cas = solveMathCasExpression(wordCasExpr, wordCasMode, 'x');
            return (
              <div className="no-print flex flex-wrap items-center gap-2 border-b border-[#D8DDE6] bg-[#EFF6FF] px-3 py-2 text-xs">
                <span className="font-semibold text-[#185ABD]">CAS (Math.js):</span>
                <select
                  value={wordCasMode}
                  onChange={(e) => setWordCasMode(e.target.value as MathCasMode)}
                  className="rounded border border-[#CBD5E1] bg-white px-2 py-1 text-xs"
                >
                  <option value="evaluate">Вычислить</option>
                  <option value="simplify">Упростить</option>
                  <option value="derivative">d/dx</option>
                </select>
                <input
                  type="text"
                  value={wordCasExpr}
                  onChange={(e) => setWordCasExpr(e.target.value)}
                  placeholder="det([[4,2],[1,3]]) или 120 km/h to m/s"
                  className="min-w-[200px] flex-1 rounded border border-[#CBD5E1] bg-white px-2 py-1 font-mono text-xs"
                />
                <span className="rounded border border-[#BFDBFE] bg-white px-2 py-1 font-mono font-semibold text-[#107C41]">
                  {cas.ok ? `= ${cas.resultText}` : cas.error}
                </span>
                <button
                  type="button"
                  disabled={!cas.ok}
                  onClick={() => {
                    if (!cas.ok) return;
                    editor
                      .chain()
                      .focus()
                      .insertContent(`<p><strong>Расчёт (Math.js):</strong> <code>${wordCasExpr}</code> = <strong>${cas.resultText}</strong></p>`)
                      .run();
                    setShowWordCasBar(false);
                    onNotify(`Результат расчёта Math.js (${cas.resultText}) вставлен в документ.`);
                  }}
                  className="rounded bg-[#185ABD] px-3 py-1 font-semibold text-white hover:bg-[#144A9C] disabled:opacity-50"
                >
                  Вставить в Word
                </button>
                <button
                  type="button"
                  onClick={() => setShowWordCasBar(false)}
                  aria-label="Закрыть CAS калькулятор"
                  className="rounded p-1 text-[#525C6E] hover:bg-[#E2E5EC]"
                >
                  <X className="h-3.5 w-3.5" />
                </button>
              </div>
            );
          })()}

          {/* Inline Highlight.js Syntax-Highlighted Code Block Bar */}
          {showCodeBar && (
            <div className="no-print flex flex-col gap-2 border-b border-[#D8DDE6] bg-[#F8FAFC] px-3 py-2.5 text-xs">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div className="flex items-center gap-2">
                  <span className="font-semibold text-[#0F172A]">Блок кода (Highlight.js):</span>
                  <select
                    value={codeLang}
                    onChange={(e) => setCodeLang(e.target.value as HighlightLangId)}
                    aria-label="Язык программирования"
                    className="rounded border border-[#CBD5E1] bg-white px-2 py-1 text-xs"
                  >
                    {HIGHLIGHT_LANGUAGES.map((l) => (
                      <option key={l.id} value={l.id}>
                        {l.label}
                      </option>
                    ))}
                  </select>
                </div>
                <div className="flex items-center gap-1.5">
                  <button
                    type="button"
                    onClick={() => {
                      const codeHtml = renderHighlightedCodeBlockHtml(codeDraft, codeLang);
                      editor.chain().focus().insertContent(codeHtml).run();
                      setShowCodeBar(false);
                      onNotify(`Блок кода (${codeLang}) с подсветкой Highlight.js вставлен в Word.`);
                    }}
                    className="rounded bg-[#0F172A] px-3 py-1 font-semibold text-white hover:bg-[#1E293B]"
                  >
                    Вставить в Word
                  </button>
                  <button
                    type="button"
                    onClick={() => setShowCodeBar(false)}
                    aria-label="Закрыть панель кода"
                    className="rounded p-1 text-[#525C6E] hover:bg-[#E2E5EC]"
                  >
                    <X className="h-3.5 w-3.5" />
                  </button>
                </div>
              </div>
              <textarea
                value={codeDraft}
                onChange={(e) => setCodeDraft(e.target.value)}
                rows={3}
                aria-label="Исходный код для вставки"
                className="w-full rounded border border-[#CBD5E1] bg-[#0F172A] px-3 py-2 font-mono text-xs text-[#E2E8F0] focus:border-[#185ABD] focus:outline-none"
              />
            </div>
          )}
        </>
      )}

      {/* Floating Selection Mini-Toolbar (authentic MS Word quick-format bar) */}
      {miniToolbarPos && !readOnly && (
        <div
          style={{ top: miniToolbarPos.top, left: miniToolbarPos.left }}
          onMouseDown={(e) => e.preventDefault()}
          className="no-print fixed z-40 flex items-center gap-0.5 rounded-md border border-[#CBD5E1] bg-white px-1.5 py-1 shadow-lg"
        >
          <button
            type="button"
            onClick={() => editor.chain().focus().toggleBold().run()}
            className={`rounded p-1.5 ${editor.isActive('bold') ? 'bg-[#EFF6FF] text-[#185ABD]' : 'text-[#334155] hover:bg-[#F3F4F6]'}`}
            title="Полужирный"
          >
            <Bold className="h-3.5 w-3.5" />
          </button>
          <button
            type="button"
            onClick={() => editor.chain().focus().toggleItalic().run()}
            className={`rounded p-1.5 ${editor.isActive('italic') ? 'bg-[#EFF6FF] text-[#185ABD]' : 'text-[#334155] hover:bg-[#F3F4F6]'}`}
            title="Курсив"
          >
            <Italic className="h-3.5 w-3.5" />
          </button>
          <button
            type="button"
            onClick={() => editor.chain().focus().toggleUnderline().run()}
            className={`rounded p-1.5 ${editor.isActive('underline') ? 'bg-[#EFF6FF] text-[#185ABD]' : 'text-[#334155] hover:bg-[#F3F4F6]'}`}
            title="Подчёркнутый"
          >
            <UnderlineIcon className="h-3.5 w-3.5" />
          </button>
          <button
            type="button"
            onClick={() => editor.chain().focus().toggleHighlight({ color: '#FEF08A' }).run()}
            className={`rounded p-1.5 ${editor.isActive('highlight') ? 'bg-[#FEF9C3] text-[#854D0E]' : 'text-[#334155] hover:bg-[#F3F4F6]'}`}
            title="Маркер"
          >
            <Highlighter className="h-3.5 w-3.5" />
          </button>
          <button
            type="button"
            onClick={() => editor.chain().focus().toggleHeading({ level: 2 }).run()}
            className={`rounded p-1.5 ${editor.isActive('heading', { level: 2 }) ? 'bg-[#EFF6FF] text-[#185ABD]' : 'text-[#334155] hover:bg-[#F3F4F6]'}`}
            title="Заголовок 2"
          >
            <Heading2 className="h-3.5 w-3.5" />
          </button>
          <button
            type="button"
            onClick={() => {
              setShowLinkInput(true);
              setMiniToolbarPos(null);
            }}
            className="rounded p-1.5 text-[#334155] hover:bg-[#F3F4F6]"
            title="Вставить ссылку"
          >
            <Link2 className="h-3.5 w-3.5" />
          </button>
          {onAskAiAboutSelection && (
            <button
              type="button"
              onClick={() => {
                const { from, to } = editor.state.selection;
                const selected = editor.state.doc.textBetween(from, to, ' ').trim();
                setMiniToolbarPos(null);
                if (!selected) return;
                onAskAiAboutSelection(
                  `Улучши стиль, исправь ошибки и сделай более убедительным следующий фрагмент документа (верни чистый HTML):\n\n«${selected}»`
                );
              }}
              className="ml-0.5 inline-flex items-center gap-1 rounded bg-[#185ABD] px-2 py-1 text-[11px] font-semibold text-white hover:bg-[#144A9C]"
              title="Отправить выделенный фрагмент в ИИ Copilot"
            >
              <Sparkles className="h-3 w-3" />
              <span>ИИ</span>
            </button>
          )}
        </div>
      )}

      {/* Quick Slash Block Inserter Bar */}
      {showSlashBar && !focusMode && !readingMode && (
        <div className="no-print flex flex-wrap items-center gap-1.5 border-b border-[#CBD5E1] bg-[#F8FAFC] px-3 py-1.5 text-xs">
          <span className="font-semibold text-[#185ABD]">Быстрые блоки (/):</span>
          {[
            { label: 'Заголовок H2', run: () => editor.chain().focus().insertContent('<h2>Новый раздел</h2><p></p>').run() },
            { label: 'Таблица 3×3', run: () => editor.chain().focus().insertTable({ rows: 3, cols: 3, withHeaderRow: true }).run() },
            { label: 'Чек-лист', run: () => editor.chain().focus().toggleTaskList().run() },
            { label: 'Цитата', run: () => editor.chain().focus().insertContent('<blockquote><p>Ключевой вывод или заметка...</p></blockquote>').run() },
            { label: 'Блок кода', run: () => editor.chain().focus().toggleCodeBlock().run() },
            { label: 'Разделитель', run: () => editor.chain().focus().setHorizontalRule().run() },
            {
              label: 'Блок КП / Смета',
              run: () =>
                editor
                  .chain()
                  .focus()
                  .insertContent(
                    '<table><tbody><tr><th>Этап</th><th>Описание</th><th>Срок</th><th>Сумма, ₽</th></tr><tr><td>1</td><td>Анализ и проектирование</td><td>5 дн.</td><td>45 000</td></tr><tr><td>2</td><td>Реализация и сдача</td><td>10 дн.</td><td>120 000</td></tr></tbody></table>'
                  )
                  .run(),
            },
            {
              label: 'Инфо-блок',
              run: () =>
                editor
                  .chain()
                  .focus()
                  .insertContent('<blockquote><p><strong>Справка:</strong> Ключевой контекст и вводные данные по разделу.</p></blockquote><p></p>')
                  .run(),
            },
            {
              label: 'Риск / Внимание',
              run: () =>
                editor
                  .chain()
                  .focus()
                  .insertContent('<blockquote><p><strong>Внимание (риск):</strong> Укажите критические ограничения и план митигации.</p></blockquote><p></p>')
                  .run(),
            },
            {
              label: 'Итог / Решение',
              run: () =>
                editor
                  .chain()
                  .focus()
                  .insertContent('<blockquote><p><strong>Принятое решение:</strong> Ответственный — срок исполнения — ожидаемый KPI.</p></blockquote><p></p>')
                  .run(),
            },
          ].map((blk) => (
            <button
              key={blk.label}
              type="button"
              onClick={() => {
                blk.run();
                onNotify(`Вставлен блок «${blk.label}».`);
              }}
              className="rounded border border-[#CBD5E1] bg-white px-2 py-0.5 text-[11px] font-medium text-[#334155] hover:border-[#185ABD] hover:text-[#185ABD]"
            >
              + {blk.label}
            </button>
          ))}
          <button
            type="button"
            onClick={() => setShowSlashBar(false)}
            aria-label="Скрыть быстрые блоки"
            className="ml-auto rounded p-0.5 text-[#64748B] hover:bg-white"
          >
            <X className="h-3.5 w-3.5" />
          </button>
        </div>
      )}

      {/* Inline KaTeX Mathematical Equation Builder Bar */}
      {showEquationBar && !focusMode && !readingMode && (
        <div className="no-print border-b border-[#CBD5E1] bg-[#EFF6FF]/75 px-3 py-2 text-xs space-y-2">
          <div className="flex flex-wrap items-center gap-1.5">
            <span className="font-semibold text-[#185ABD]">Конструктор уравнений KaTeX:</span>
            {[
              { label: 'Квадратное', tex: 'x = \\frac{-b \\pm \\sqrt{b^2 - 4ac}}{2a}' },
              { label: 'Интеграл', tex: '\\int_{0}^{\\infty} e^{-x^2}\\,dx = \\frac{\\sqrt{\\pi}}{2}' },
              { label: 'Сумма ряда', tex: 'S_n = \\sum_{i=1}^{n} a_i \\cdot q^{i-1}' },
              { label: 'Ст. отклонение', tex: '\\sigma = \\sqrt{\\frac{1}{N}\\sum_{i=1}^{N}(x_i - \\mu)^2}' },
              { label: 'Матрица 2×2', tex: '\\det(A) = a_{11}a_{22} - a_{12}a_{21}' },
            ].map((preset) => (
              <button
                key={preset.label}
                type="button"
                onClick={() => setEquationLatex(preset.tex)}
                className="rounded border border-[#BFDBFE] bg-white px-2 py-0.5 text-[11px] font-medium text-[#185ABD] hover:bg-[#DBEAFE]"
              >
                {preset.label}
              </button>
            ))}
            <button
              type="button"
              onClick={() => setShowEquationBar(false)}
              aria-label="Закрыть конструктор уравнений"
              className="ml-auto rounded p-0.5 text-[#64748B] hover:bg-white"
            >
              <X className="h-3.5 w-3.5" />
            </button>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <input
              type="text"
              value={equationLatex}
              onChange={(e) => setEquationLatex(e.target.value)}
              placeholder="Введите LaTeX формулу..."
              aria-label="LaTeX выражение"
              className="min-w-[220px] flex-1 rounded border border-[#CBD5E1] bg-white px-2.5 py-1 font-mono text-xs text-[#1E2430]"
            />
            <div className="rounded border border-[#DBEAFE] bg-white px-3 py-1 text-sm text-[#1E2430]">
              <KatexFormula latex={equationLatex} />
            </div>
            <button
              type="button"
              onClick={handleInsertEquationIntoWord}
              className="rounded bg-[#185ABD] px-3 py-1.5 font-semibold text-white hover:bg-[#144A9C]"
            >
              Вставить в документ
            </button>
          </div>
        </div>
      )}

      {/* Main Document Desk: Outline Sidebar + A4 WYSIWYG Page + Optional Comments / Version Diff */}
      <div className={`flex flex-1 min-h-0 overflow-hidden ${darkChrome ? 'bg-[#1E2430]' : ''}`}>
        {/* Live Document Outline Sidebar */}
        {showOutline && !focusMode && !readingMode && (
          <aside className="no-print hidden lg:flex w-60 shrink-0 flex-col border-r border-[#D8DDE6] bg-white p-3">
            <div className="flex items-center justify-between border-b border-[#EEF1F5] pb-2 text-xs font-semibold text-[#1E2430]">
              <span>Навигация</span>
              <button
                type="button"
                onClick={() => setShowOutline(false)}
                aria-label="Скрыть навигацию"
                className="rounded p-0.5 text-[#64748B] hover:bg-[#F3F4F6]"
              >
                <X className="h-3.5 w-3.5" />
              </button>
            </div>
            <div className="mt-2 flex-1 overflow-y-auto space-y-1">
              {headings.length === 0 ? (
                <p className="text-[11px] text-[#64748B]">
                  Добавьте заголовки H1–H3 для быстрой навигации по разделам.
                </p>
              ) : (
                headings.map((h) => (
                  <button
                    key={`${h.index}-${h.text}`}
                    type="button"
                    onClick={() => scrollToHeading(h.index)}
                    className={`block w-full truncate rounded px-2 py-1.5 text-left text-xs transition-colors hover:bg-[#EFF6FF] hover:text-[#185ABD] ${
                      h.level === 1
                        ? 'font-semibold text-[#1E2430]'
                        : h.level === 2
                          ? 'pl-4 text-[#334155]'
                          : 'pl-6 text-[11px] text-[#525C6E]'
                    }`}
                  >
                    {h.text}
                  </button>
                ))
              )}
            </div>
          </aside>
        )}

        {/* Centered Authentic A4 Paper Canvas */}
        <div ref={pageContainerRef} className="flex-1 overflow-y-auto px-3 py-5 sm:px-8 sm:py-7 pb-20 md:pb-7">
          <div
            ref={paperSheetRef}
            className={`tz-print-sheet relative overflow-hidden mx-auto rounded-sm shadow-sm transition-all ${pageWidthClass} ${pagePaddingClass} ${
              pageColor === 'cream'
                ? 'bg-[#FAF6EE] text-[#292524] border border-[#E7DEC8]'
                : pageColor === 'sepia'
                  ? 'bg-[#F4ECD8] text-[#3B2F23] border border-[#DFD2B5]'
                  : pageColor === 'slate'
                    ? 'bg-[#1E293B] text-[#F1F5F9] border border-[#334155]'
                    : 'bg-white text-[#1E2430] border border-[#D8DDE6]'
            } ${
              dropCapEnabled ? '[&_.omni-prose>p:first-of-type::first-letter]:float-left [&_.omni-prose>p:first-of-type::first-letter]:mr-2 [&_.omni-prose>p:first-of-type::first-letter]:text-5xl [&_.omni-prose>p:first-of-type::first-letter]:font-bold [&_.omni-prose>p:first-of-type::first-letter]:leading-none [&_.omni-prose>p:first-of-type::first-letter]:text-[#185ABD]' : ''
            }`}
            style={{
              fontFamily,
              fontSize: `${Math.round((fontSizePt * zoom) / 100)}px`,
              lineHeight,
            }}
          >
            {showLineNumbers && (
              <div
                aria-hidden="true"
                className="no-print pointer-events-none select-none absolute left-2 top-16 bottom-12 flex flex-col justify-between font-mono text-[10px] tabular-nums text-[#94A3B8]/80"
              >
                {Array.from({ length: 24 }, (_, idx) => (
                  <span key={idx}>{idx + 1}</span>
                ))}
              </div>
            )}
            {pageBorder !== 'none' && (
              <div
                aria-hidden="true"
                className={`pointer-events-none absolute inset-3 sm:inset-4 rounded-xs ${
                  pageBorder === 'double'
                    ? 'border-4 border-double border-[#185ABD]/45'
                    : 'border border-[#94A3B8]/65'
                }`}
              />
            )}

            {watermarkText && (
              <div
                aria-hidden="true"
                className="pointer-events-none select-none absolute inset-0 flex items-center justify-center overflow-hidden"
              >
                <span
                  className={`-rotate-35 text-5xl sm:text-7xl font-black tracking-widest uppercase ${
                    pageColor === 'slate' ? 'text-white/[0.08]' : 'text-[#185ABD]/[0.07]'
                  }`}
                >
                  {watermarkText}
                </span>
              </div>
            )}

            {showRuler && !focusMode && !readingMode && (
              <div
                aria-hidden="true"
                className="no-print mb-4 flex items-center justify-between border-b border-[#E2E5EC] pb-1.5 font-mono text-[10px] text-[#94A3B8]"
              >
                <span>0</span>
                <span>· 2 ·</span>
                <span>· 4 ·</span>
                <span>· 6 ·</span>
                <span>· 8 ·</span>
                <span>· 10 ·</span>
                <span>· 12 ·</span>
                <span>· 14 ·</span>
                <span>18 см</span>
              </div>
            )}

            {headerText && (
              <div
                className={`mb-4 border-b border-dashed pb-2 text-[11px] ${
                  pageColor === 'slate'
                    ? 'border-[#475569] text-[#94A3B8]'
                    : 'border-[#E2E5EC] text-[#64748B]'
                }`}
              >
                {headerText}
              </div>
            )}

            <div className={`relative z-10 ${columnsCount === 2 ? 'md:columns-2 md:gap-8' : ''}`}>
              <EditorContent editor={editor} />
            </div>

            {footerText && (
              <div
                className={`mt-8 border-t border-dashed pt-2 flex items-center justify-between text-[11px] ${
                  pageColor === 'slate'
                    ? 'border-[#475569] text-[#94A3B8]'
                    : 'border-[#E2E5EC] text-[#64748B]'
                }`}
              >
                <span>{footerText}</span>
                <span className="font-mono tabular-nums">{new Date().toLocaleDateString('ru-RU')}</span>
              </div>
            )}
          </div>
        </div>

        {/* Optional Time-Travel Version History & Line Diff Sidebar */}
        {showVersions && !focusMode && !readingMode && (
          <aside className="no-print w-80 shrink-0 border-l border-[#D8DDE6] bg-white p-4 flex flex-col gap-3">
            <div className="flex items-center justify-between border-b border-[#EEF1F5] pb-2 text-xs font-semibold text-[#1E2430]">
              <span>История версий и Diff</span>
              <button
                type="button"
                onClick={() => setShowVersions(false)}
                className="rounded p-0.5 text-[#64748B] hover:bg-[#F3F4F6]"
              >
                <X className="h-3.5 w-3.5" />
              </button>
            </div>
            <button
              type="button"
              onClick={() => handleSaveSnapshot()}
              className="w-full rounded bg-[#185ABD] px-3 py-1.5 text-xs font-semibold text-white hover:bg-[#144A9C]"
            >
              + Сохранить снимок сейчас
            </button>
            <div className="flex-1 overflow-y-auto space-y-2.5">
              {snapshots.length === 0 ? (
                <p className="text-[11px] text-[#64748B]">
                  Нажмите Ctrl+S или кнопку выше, чтобы зафиксировать точку восстановления документа.
                </p>
              ) : (
                snapshots.map((snap) => {
                  const isComparing = diffSnapshotId === snap.id;
                  const diffLines = isComparing
                    ? computeLineDiff(snap.plainText, plainTextSnapshot).filter((l) => l.type !== 'same')
                    : [];
                  return (
                    <div key={snap.id} className="rounded border border-[#CBD5E1] bg-[#F8FAFC] p-2.5 text-xs space-y-2">
                      <div className="flex items-center justify-between">
                        <span className="font-semibold text-[#1E2430]">{snap.label}</span>
                        <span className="font-mono text-[10px] text-[#64748B]">{snap.createdAt}</span>
                      </div>
                      <div className="flex items-center gap-2">
                        <button
                          type="button"
                          onClick={() => setDiffSnapshotId(isComparing ? null : snap.id)}
                          className="rounded border border-[#CBD5E1] bg-white px-2 py-1 text-[11px] font-medium text-[#185ABD] hover:bg-[#EFF6FF]"
                        >
                          {isComparing ? 'Скрыть Diff' : 'Сравнить'}
                        </button>
                        <button
                          type="button"
                          onClick={() => {
                            editor.commands.setContent(snap.html);
                            extractHeadingsFromEditor(editor);
                            setPlainTextSnapshot(editor.getText());
                            onNotify(`Восстановлена «${snap.label}».`);
                          }}
                          className="inline-flex items-center gap-1 rounded bg-white border border-[#CBD5E1] px-2 py-1 text-[11px] font-medium text-[#334155] hover:bg-[#F1F5F9]"
                        >
                          <RotateCcw className="h-3 w-3" />
                          <span>Откатить</span>
                        </button>
                      </div>
                      {isComparing && (
                        <div className="max-h-40 overflow-y-auto rounded border border-[#E2E5EC] bg-white p-1.5 font-mono text-[10px] space-y-0.5">
                          {diffLines.length === 0 ? (
                            <div className="text-[#64748B]">Изменений нет.</div>
                          ) : (
                            diffLines.slice(0, 20).map((d, i) => (
                              <div
                                key={i}
                                className={
                                  d.type === 'added'
                                    ? 'bg-[#DCFCE7] text-[#166534] px-1'
                                    : 'bg-[#FEE2E2] text-[#991B1B] px-1'
                                }
                              >
                                {d.type === 'added' ? '+ ' : '- '}
                                {d.text}
                              </div>
                            ))
                          )}
                        </div>
                      )}
                    </div>
                  );
                })
              )}
            </div>
          </aside>
        )}

        {/* Optional Review Comments Panel */}
        {showComments && !focusMode && !readingMode && (
          <aside className="no-print w-72 shrink-0 border-l border-[#D8DDE6] bg-white p-4 flex flex-col gap-3">
            <div className="flex items-center justify-between border-b border-[#EEF1F5] pb-2 text-xs font-semibold text-[#1E2430]">
              <span>Комментарии</span>
              <button
                type="button"
                onClick={() => setShowComments(false)}
                className="rounded p-0.5 text-[#64748B] hover:bg-[#F3F4F6]"
              >
                <X className="h-3.5 w-3.5" />
              </button>
            </div>
            <div className="flex gap-1.5">
              <input
                type="text"
                value={commentDraft}
                onChange={(e) => setCommentDraft(e.target.value)}
                placeholder="Замечание..."
                className="flex-1 rounded border border-[#CBD5E1] px-2.5 py-1.5 text-xs"
              />
              <button
                type="button"
                onClick={() => {
                  if (!commentDraft.trim()) return;
                  setComments((prev) => [
                    {
                      id: `c-${Date.now()}`,
                      author: 'Вы',
                      text: commentDraft.trim(),
                      createdAt: new Date().toLocaleTimeString('ru-RU', { hour: '2-digit', minute: '2-digit' }),
                      resolved: false,
                    },
                    ...prev,
                  ]);
                  setCommentDraft('');
                }}
                className="rounded bg-[#185ABD] px-2.5 py-1.5 text-xs font-semibold text-white"
              >
                +
              </button>
            </div>
            <div className="flex-1 overflow-y-auto space-y-2">
              {comments.map((c) => (
                <div
                  key={c.id}
                  className={`rounded border p-2.5 text-xs ${
                    c.resolved ? 'border-[#E2E5EC] bg-[#F8FAFC] opacity-65' : 'border-[#CBD5E1] bg-white'
                  }`}
                >
                  <div className="flex items-center justify-between text-[11px] text-[#64748B]">
                    <span className="font-semibold text-[#1E2430]">{c.author}</span>
                    <span>{c.createdAt}</span>
                  </div>
                  <p className="mt-1 text-[#334155]">{c.text}</p>
                  <button
                    type="button"
                    onClick={() =>
                      setComments((prev) =>
                        prev.map((item) => (item.id === c.id ? { ...item, resolved: !item.resolved } : item))
                      )
                    }
                    className="mt-1.5 text-[11px] font-medium text-[#185ABD] hover:underline"
                  >
                    {c.resolved ? 'Вернуть' : 'Решено'}
                  </button>
                </div>
              ))}
            </div>
          </aside>
        )}
      </div>

      {/* MS Word Bottom Status Bar with Word Goal Progress */}
      <div className="no-print hidden md:flex items-center justify-between border-t border-[#D8DDE6] bg-[#F8FAFC] px-4 py-1.5 text-[11px] text-[#525C6E]">
        <div className="flex items-center gap-3 font-mono tabular-nums">
          <span>Слов: {stats.words}</span>
          <span>·</span>
          <span>Симв.: {stats.chars}</span>
          <span>·</span>
          <span>~{stats.readingMinutes} мин чтения</span>
          <span>·</span>
          <button
            type="button"
            onClick={() => setWordGoal((g) => (g === 300 ? 500 : g === 500 ? 1000 : 300))}
            title="Нажмите, чтобы изменить цель по словам"
            className="inline-flex items-center gap-1.5 hover:text-[#185ABD]"
          >
            <span>Цель: {Math.min(100, Math.round((stats.words / wordGoal) * 100))}% ({wordGoal})</span>
            <span className="inline-block h-1.5 w-14 overflow-hidden rounded-full bg-[#CBD5E1]">
              <span
                className="block h-full bg-[#185ABD] transition-all"
                style={{ width: `${Math.min(100, Math.round((stats.words / wordGoal) * 100))}%` }}
              />
            </span>
          </button>
          {watermarkText && (
            <>
              <span>·</span>
              <span className="text-[#185ABD] font-semibold">Штамп: {watermarkText}</span>
            </>
          )}
        </div>
        <div className="flex items-center gap-3">
          <span>Автосохранение: Локально · Версий: {snapshots.length}</span>
          <span className="font-mono tabular-nums">{zoom}%</span>
        </div>
      </div>

      {/* Handwritten Digital Signature Modal (signature_pad) */}
      <SignaturePadModal
        open={signatureModalOpen}
        onClose={() => setSignatureModalOpen(false)}
        onInsertSignature={(pngDataUrl, caption) => {
          const safeCaption = caption
            ? `<p><em>${caption.replace(/</g, '&lt;').replace(/>/g, '&gt;')}</em> · ${new Date().toLocaleDateString('ru-RU')}</p>`
            : '';
          editor
            .chain()
            .focus()
            .insertContent(`<p><img src="${pngDataUrl}" alt="Рукописная подпись" /></p>${safeCaption}`)
            .run();
          onNotify('Рукописная подпись вставлена в документ Word.');
        }}
      />

      <WordProModal
        open={wordProModalOpen}
        plainText={editor.getText()}
        headerText={pageHeaderText}
        footerText={pageFooterText}
        onChangeHeaderFooter={(h, f) => {
          setPageHeaderText(h);
          setPageFooterText(f);
        }}
        onInsertHtml={(html) => {
          editor.chain().focus().insertContent(html).run();
        }}
        onApplyAutoFixText={(raw) => {
          const fixed = applyTypographyFixes(raw);
          const paragraphs = fixed
            .split(/\n{2,}/)
            .map((p) => `<p>${p.replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/\n/g, '<br/>')}</p>`)
            .join('');
          editor.commands.setContent(paragraphs);
        }}
        onClose={() => setWordProModalOpen(false)}
        onNotify={onNotify}
      />
    </div>
  );
}
