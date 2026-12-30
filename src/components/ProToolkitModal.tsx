import { useEffect, useMemo, useState } from 'react';
import {
  Activity,
  AlertTriangle,
  Archive,
  Calculator,
  CheckCircle2,
  ClipboardCopy,
  Clock,
  FileSpreadsheet,
  FileText,
  GitCompareArrows,
  Grid2x2,
  Hash,
  ListOrdered,
  Play,
  Presentation,
  QrCode,
  Receipt,
  RotateCcw,
  Shield,
  Sparkles,
  Square,
  Table2,
  Trash2,
  Wand2,
  X,
} from 'lucide-react';
import type { ExcelSheetData, SlideDocumentItem } from '../utils/openXmlCodecs';
import { evaluateCellValue, colIndexToLetter, type CellGrid } from '../utils/formulaEngine';
import { generateQrCodeDataUrl } from '../utils/wordDiffDonor';
import {
  applySmartRussianTypography,
  auditExcelSheetHealth,
  buildLoanAnnuitySchedule,
  buildMarginBreakEvenSheet,
  buildMatrix2x2Slide,
  buildPresenterHandoutHtml,
  buildRussianInvoiceHtml,
  buildUtmUrl,
  buildVCardPayload,
  compareSnapshotsDiff,
  computeAbcAnalysisSheet,
  deleteWorkspaceSnapshot,
  extractTemplateVariables,
  formatPomodoroClock,
  generateSyntheticBusinessDataset,
  lintSlideDeck,
  loadWorkspaceSnapshots,
  numberHeadingsAndBuildToc,
  parseHtmlOrMarkdownTableToGrid,
  redactPiiLocal,
  regexFindReplaceGrid,
  replaceDocumentVariables,
  rowsToCellGrid,
  saveWorkspaceSnapshot,
  transformGridCaseOrTrim,
  wrapFormulaWithIferror,
  type GridTransformMode,
  type WorkspaceSnapshotRecord,
} from '../utils/proOfficeFeatures';

type ToolkitTab = 'word' | 'excel' | 'slides' | 'workspace';

interface ProToolkitModalProps {
  open: boolean;
  initialTab?: ToolkitTab;
  darkChrome?: boolean;
  onClose: () => void;
  // Current workspace accessors & mutators
  getWordState: () => { title: string; html: string; plainText: string };
  applyWordHtml: (html: string, title?: string) => void;
  appendWordHtml: (html: string) => void;
  getExcelState: () => { title: string; sheets: ExcelSheetData[] };
  applyExcelAddSheet: (name: string, rows: string[][]) => void;
  applyExcelUpdateActiveGrid: (grid: CellGrid) => void;
  applyFullExcelWorkbook: (title: string, sheets: ExcelSheetData[]) => void;
  getSlidesState: () => { title: string; slides: SlideDocumentItem[] };
  applySlidesAppend: (slide: SlideDocumentItem) => void;
  applyFullSlidesDeck: (title: string, slides: SlideDocumentItem[]) => void;
  onSwitchModule: (mode: 'word' | 'excel' | 'powerpoint') => void;
  onNotify: (msg: string) => void;
}

export function ProToolkitModal({
  open,
  initialTab = 'word',
  darkChrome = false,
  onClose,
  getWordState,
  applyWordHtml,
  appendWordHtml,
  getExcelState,
  applyExcelAddSheet,
  applyExcelUpdateActiveGrid,
  applyFullExcelWorkbook,
  getSlidesState,
  applySlidesAppend,
  applyFullSlidesDeck,
  onSwitchModule,
  onNotify,
}: ProToolkitModalProps) {
  const [tab, setTab] = useState<ToolkitTab>(initialTab);

  // Word Pro states
  const [invoiceNumber, setInvoiceNumber] = useState('2026-041');
  const [invoiceSupplier, setInvoiceSupplier] = useState('ООО «ОмниТех Решения»');
  const [invoiceCustomer, setInvoiceCustomer] = useState('АО «Альфа Логистика»');
  const [invoiceItemName, setInvoiceItemName] = useState('Корпоративная лицензия OmniOffice Pro + поддержка');
  const [invoiceQty, setInvoiceQty] = useState('2');
  const [invoicePrice, setInvoicePrice] = useState('62500');
  const [invoiceVatRate, setInvoiceVatRate] = useState<0 | 10 | 20>(20);
  const [invoiceVatMode, setInvoiceVatMode] = useState<'included' | 'on_top'>('on_top');
  const [varValues, setVarValues] = useState<Record<string, string>>({});
  const [pomodoroSec, setPomodoroSec] = useState(25 * 60);
  const [pomodoroRunning, setPomodoroRunning] = useState(false);

  // Excel Pro states
  const [loanPrincipal, setLoanPrincipal] = useState('1500000');
  const [loanRate, setLoanRate] = useState('16');
  const [loanMonths, setLoanMonths] = useState('24');
  const [bePrice, setBePrice] = useState('4500');
  const [beVarCost, setBeVarCost] = useState('1800');
  const [beFixedCost, setBeFixedCost] = useState('270000');
  const [synthRows, setSynthRows] = useState('30');
  const [regexPattern, setRegexPattern] = useState('');
  const [regexReplace, setRegexReplace] = useState('');
  const [pasteTableRaw, setPasteTableRaw] = useState(
    '| Отдел | Бюджет | Факт |\n| --- | --- | --- |\n| Разработка | 450000 | 420000 |\n| Маркетинг | 210000 | 195000 |'
  );
  const [abcLabelCol, setAbcLabelCol] = useState(0);
  const [abcValueCol, setAbcValueCol] = useState(2);

  // Slides Pro states
  const [matrixTitle, setMatrixTitle] = useState('Матрица приоритетов Q1');
  const [matrixQ1, setMatrixQ1] = useState('ИИ-команды и авто-отчёты');
  const [matrixQ2, setMatrixQ2] = useState('Кластерная синхронизация');
  const [matrixQ3, setMatrixQ3] = useState('Быстрые шаблоны счетов');
  const [matrixQ4, setMatrixQ4] = useState('Архивные форматы');

  // Workspace vCard / UTM / Snapshots
  const [vcName, setVcName] = useState('Алексей Смирнов');
  const [vcOrg, setVcOrg] = useState('OmniOffice');
  const [vcPhone, setVcPhone] = useState('+7 (999) 123-45-67');
  const [vcEmail, setVcEmail] = useState('team@omnioffice.local');
  const [vcQrUrl, setVcQrUrl] = useState<string>('');
  const [utmBase, setUtmBase] = useState('https://omnioffice.local');
  const [utmSource, setUtmSource] = useState('telegram');
  const [utmMedium, setUtmMedium] = useState('post');
  const [utmCampaign, setUtmCampaign] = useState('release_v2');
  const [snapshotLabel, setSnapshotLabel] = useState('');
  const [snapshots, setSnapshots] = useState<WorkspaceSnapshotRecord[]>(() => loadWorkspaceSnapshots());
  const [diffSnapshotId, setDiffSnapshotId] = useState<string>('');

  useEffect(() => {
    if (open) {
      setTab(initialTab);
      setSnapshots(loadWorkspaceSnapshots());
    }
  }, [open, initialTab]);

  useEffect(() => {
    if (!open) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [open, onClose]);

  useEffect(() => {
    if (!pomodoroRunning) return;
    const id = window.setInterval(() => {
      setPomodoroSec((prev) => {
        if (prev <= 1) {
          setPomodoroRunning(false);
          onNotify('Таймер Помодоро (25:00) завершён — сделайте короткий перерыв.');
          return 25 * 60;
        }
        return prev - 1;
      });
    }, 1000);
    return () => window.clearInterval(id);
  }, [pomodoroRunning, onNotify]);

  const wordState = open ? getWordState() : { title: '', html: '', plainText: '' };
  const excelState = open ? getExcelState() : { title: '', sheets: [] };
  const slidesState = open ? getSlidesState() : { title: '', slides: [] };
  const activeSheet = excelState.sheets[0];

  const detectedVars = useMemo(() => extractTemplateVariables(wordState.html), [wordState.html]);

  const excelAudit = useMemo(() => {
    if (!activeSheet) return { issues: [], formulaCount: 0, errorCount: 0 };
    return auditExcelSheetHealth(activeSheet.grid, evaluateCellValue);
  }, [activeSheet]);

  const excelHeaders = useMemo(() => {
    if (!activeSheet) return [];
    const out: Array<{ idx: number; label: string }> = [];
    for (let c = 0; c < 10; c += 1) {
      const val = activeSheet.grid[`${colIndexToLetter(c)}1`];
      if (val !== undefined && String(val).trim()) {
        out.push({ idx: c, label: `${colIndexToLetter(c)}: ${String(val).trim()}` });
      }
    }
    return out;
  }, [activeSheet]);

  const slideLint = useMemo(() => lintSlideDeck(slidesState.slides), [slidesState.slides]);

  const activeDiff = useMemo(() => {
    const snap = snapshots.find((s) => s.id === diffSnapshotId) || snapshots[0];
    if (!snap) return null;
    const oldPlain = snap.wordHtml.replace(/<[^>]+>/g, '\n');
    return {
      snap,
      result: compareSnapshotsDiff(oldPlain, wordState.plainText),
    };
  }, [snapshots, diffSnapshotId, wordState.plainText]);

  if (!open) return null;

  const panelBg = darkChrome
    ? 'border-[#334155] bg-[#0F172A] text-[#F1F5F9]'
    : 'border-[#CBD5E1] bg-white text-[#1E2430]';
  const cardCls = darkChrome
    ? 'rounded-lg border border-[#334155] bg-[#1E293B] p-3.5 space-y-2.5'
    : 'rounded-lg border border-[#E2E8F0] bg-[#F8FAFC] p-3.5 space-y-2.5';
  const inputCls = darkChrome
    ? 'w-full rounded border border-[#475569] bg-[#0F172A] px-2.5 py-1.5 text-xs text-white focus:outline-none focus:border-[#60A5FA]'
    : 'w-full rounded border border-[#CBD5E1] bg-white px-2.5 py-1.5 text-xs text-[#1E2430] focus:outline-none focus:border-[#185ABD]';

  const handleGenerateVCardQr = async () => {
    try {
      const vcard = buildVCardPayload({
        fullName: vcName,
        org: vcOrg,
        phone: vcPhone,
        email: vcEmail,
      });
      const url = await generateQrCodeDataUrl(vcard);
      setVcQrUrl(url);
      onNotify('QR-код визитки vCard 3.0 сгенерирован.');
    } catch {
      onNotify('Не удалось сформировать QR-код.');
    }
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-[#0F172A]/60 p-3 sm:p-5"
      role="dialog"
      aria-modal="true"
      aria-label="Центр Pro-инструментов OmniOffice (20 функций)"
      onClick={onClose}
    >
      <div
        className={`flex max-h-[90vh] w-full max-w-4xl flex-col overflow-hidden rounded-xl border shadow-2xl ${panelBg}`}
        onClick={(e) => e.stopPropagation()}
      >
        {/* Header */}
        <div className="flex items-center justify-between gap-3 border-b border-current/10 px-4 py-3">
          <div className="min-w-0">
            <h2 className="text-sm sm:text-base font-bold tracking-tight flex items-center gap-2">
              <Sparkles className="h-4 w-4 text-[#185ABD] shrink-0" />
              <span className="truncate">Центр Pro-инструментов OmniOffice · 20 функций</span>
            </h2>
            <p className="text-[11px] opacity-75 truncate">
              Автоматизация документов, финансовые калькуляторы, аудит таблиц, линтер слайдов и снимки версий
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Закрыть Pro-инструменты"
            className="inline-flex min-h-[44px] min-w-[44px] items-center justify-center rounded-md hover:bg-current/10 shrink-0"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        {/* Category Tabs */}
        <div className="grid grid-cols-2 sm:grid-cols-4 border-b border-current/10 text-xs font-semibold">
          {(
            [
              { id: 'word', label: 'Word Pro (7)', icon: FileText, activeCls: 'border-[#185ABD] text-[#185ABD]' },
              { id: 'excel', label: 'Excel Pro (7)', icon: FileSpreadsheet, activeCls: 'border-[#107C41] text-[#107C41]' },
              { id: 'slides', label: 'Slides Pro (4)', icon: Presentation, activeCls: 'border-[#C43E1C] text-[#C43E1C]' },
              { id: 'workspace', label: 'Версии и QR/UTM (2)', icon: Archive, activeCls: 'border-[#475569] text-[#185ABD]' },
            ] as const
          ).map(({ id, label, icon: Icon, activeCls }) => (
            <button
              key={id}
              type="button"
              onClick={() => setTab(id)}
              className={`flex items-center justify-center gap-1.5 py-2.5 px-2 border-b-2 transition-colors whitespace-nowrap ${
                tab === id ? activeCls : 'border-transparent opacity-70 hover:opacity-100'
              }`}
            >
              <Icon className="h-3.5 w-3.5 shrink-0" />
              <span>{label}</span>
            </button>
          ))}
        </div>

        {/* Body */}
        <div
          className={`flex-1 overflow-y-auto p-4 space-y-4 text-xs ${
            darkChrome ? 'bg-[#0F172A]' : 'bg-white'
          }`}
        >
          {tab === 'word' && (
            <div className="grid grid-cols-1 md:grid-cols-2 gap-3.5">
              {/* 1. Auto-Numbering & TOC */}
              <div className={cardCls}>
                <div className="flex items-center justify-between gap-2">
                  <span className="font-bold flex items-center gap-1.5">
                    <ListOrdered className="h-4 w-4 text-[#185ABD]" />
                    1. Авто-нумерация и Содержание (TOC)
                  </span>
                </div>
                <p className="text-[11px] opacity-80">
                  Нумерует заголовки H1/H2/H3 (1., 1.1., 1.1.1.) и вставляет структурированное оглавление в начало документа Word.
                </p>
                <button
                  type="button"
                  onClick={() => {
                    const res = numberHeadingsAndBuildToc(wordState.html);
                    if (res.headingsCount === 0) {
                      onNotify('В документе Word не найдено заголовков H1–H3.');
                      return;
                    }
                    applyWordHtml(res.html);
                    onSwitchModule('word');
                    onNotify(`Пронумеровано заголовков: ${res.headingsCount}, добавлено оглавление.`);
                  }}
                  className="inline-flex items-center gap-1.5 rounded bg-[#185ABD] px-3 py-1.5 font-semibold text-white hover:bg-[#144A9C]"
                >
                  <ListOrdered className="h-3.5 w-3.5" />
                  <span>Пронумеровать и создать TOC</span>
                </button>
              </div>

              {/* 4. Smart Russian Typography */}
              <div className={cardCls}>
                <div className="font-bold flex items-center gap-1.5">
                  <Wand2 className="h-4 w-4 text-[#185ABD]" />
                  <span>4. Умный типограф («ёлочки», тире —, пробелы)</span>
                </div>
                <p className="text-[11px] opacity-80">
                  Безопасно для HTML-тегов заменяет прямые кавычки на «ёлочки», дефисы между словами на длинное тире — и чистит двойные пробелы.
                </p>
                <button
                  type="button"
                  onClick={() => {
                    const res = applySmartRussianTypography(wordState.html);
                    applyWordHtml(res.html);
                    onSwitchModule('word');
                    onNotify(
                      res.changes > 0
                        ? `Типографика обновлена в ${res.changes} текстовых блоках.`
                        : 'Типографика уже соответствует стандарту.'
                    );
                  }}
                  className="inline-flex items-center gap-1.5 rounded bg-[#185ABD] px-3 py-1.5 font-semibold text-white hover:bg-[#144A9C]"
                >
                  <Sparkles className="h-3.5 w-3.5" />
                  <span>Применить типограф</span>
                </button>
              </div>

              {/* 2. Invoice + VAT + Sum in Words */}
              <div className={`${cardCls} md:col-span-2`}>
                <div className="font-bold flex items-center gap-1.5">
                  <Receipt className="h-4 w-4 text-[#185ABD]" />
                  <span>2. Генератор Счёта на оплату с НДС и суммой прописью</span>
                </div>
                <div className="grid grid-cols-1 sm:grid-cols-3 gap-2">
                  <input
                    value={invoiceNumber}
                    onChange={(e) => setInvoiceNumber(e.target.value)}
                    placeholder="Номер счёта"
                    className={inputCls}
                  />
                  <input
                    value={invoiceSupplier}
                    onChange={(e) => setInvoiceSupplier(e.target.value)}
                    placeholder="Поставщик"
                    className={inputCls}
                  />
                  <input
                    value={invoiceCustomer}
                    onChange={(e) => setInvoiceCustomer(e.target.value)}
                    placeholder="Покупатель"
                    className={inputCls}
                  />
                </div>
                <div className="grid grid-cols-1 sm:grid-cols-4 gap-2">
                  <input
                    value={invoiceItemName}
                    onChange={(e) => setInvoiceItemName(e.target.value)}
                    placeholder="Услуга или товар"
                    className={`${inputCls} sm:col-span-2`}
                  />
                  <input
                    type="number"
                    min="1"
                    value={invoiceQty}
                    onChange={(e) => setInvoiceQty(e.target.value)}
                    placeholder="Кол-во"
                    className={inputCls}
                  />
                  <input
                    type="number"
                    min="0"
                    value={invoicePrice}
                    onChange={(e) => setInvoicePrice(e.target.value)}
                    placeholder="Цена ₽"
                    className={inputCls}
                  />
                </div>
                <div className="flex flex-wrap items-center gap-2">
                  <select
                    value={invoiceVatRate}
                    onChange={(e) => setInvoiceVatRate(Number(e.target.value) as 0 | 10 | 20)}
                    className="rounded border border-[#CBD5E1] bg-white px-2.5 py-1.5 text-xs text-[#1E2430]"
                  >
                    <option value={0}>Без НДС</option>
                    <option value={10}>НДС 10%</option>
                    <option value={20}>НДС 20%</option>
                  </select>
                  <select
                    value={invoiceVatMode}
                    onChange={(e) => setInvoiceVatMode(e.target.value as 'included' | 'on_top')}
                    className="rounded border border-[#CBD5E1] bg-white px-2.5 py-1.5 text-xs text-[#1E2430]"
                  >
                    <option value="on_top">НДС сверху</option>
                    <option value="included">НДС в том числе</option>
                  </select>
                  <button
                    type="button"
                    onClick={() => {
                      const inv = buildRussianInvoiceHtml({
                        invoiceNumber,
                        dateStr: new Date().toLocaleDateString('ru-RU'),
                        supplier: invoiceSupplier,
                        customer: invoiceCustomer,
                        vatRate: invoiceVatRate,
                        vatMode: invoiceVatMode,
                        items: [
                          {
                            name: invoiceItemName,
                            qty: Number(invoiceQty) || 1,
                            unit: 'шт.',
                            price: Number(invoicePrice) || 0,
                          },
                        ],
                      });
                      appendWordHtml(inv.html);
                      onSwitchModule('word');
                      onNotify(`Счёт на ${inv.total.toLocaleString('ru-RU')} ₽ (${inv.amountInWords}) вставлен в Word.`);
                    }}
                    className="inline-flex items-center gap-1.5 rounded bg-[#185ABD] px-3 py-1.5 font-semibold text-white hover:bg-[#144A9C]"
                  >
                    <Receipt className="h-3.5 w-3.5" />
                    <span>Вставить счёт в Word</span>
                  </button>
                </div>
              </div>

              {/* 3. Template Variables Substitution */}
              <div className={cardCls}>
                <div className="font-bold flex items-center gap-1.5">
                  <Hash className="h-4 w-4 text-[#185ABD]" />
                  <span>3. Авто-подстановка переменных {'{{Поле}}'}</span>
                </div>
                {detectedVars.length === 0 ? (
                  <p className="text-[11px] opacity-75">
                    В текущем документе Word пока нет токенов вида {'{{Компания}}'} или {'{{Сумма}}'}. Добавьте их в текст или вставьте шаблон.
                  </p>
                ) : (
                  <div className="space-y-2">
                    {detectedVars.slice(0, 6).map((v) => (
                      <label key={v} className="block space-y-0.5">
                        <span className="text-[11px] font-semibold">{v}</span>
                        <input
                          value={varValues[v] ?? ''}
                          onChange={(e) => setVarValues((prev) => ({ ...prev, [v]: e.target.value }))}
                          placeholder={`Значение для {{${v}}}`}
                          className={inputCls}
                        />
                      </label>
                    ))}
                    <button
                      type="button"
                      onClick={() => {
                        const res = replaceDocumentVariables(wordState.html, varValues);
                        if (res.replacedCount === 0) {
                          onNotify('Заполните хотя бы одно поле для подстановки.');
                          return;
                        }
                        applyWordHtml(res.html);
                        onSwitchModule('word');
                        onNotify(`Подставлено переменных: ${res.replacedCount}.`);
                      }}
                      className="rounded bg-[#185ABD] px-3 py-1.5 font-semibold text-white hover:bg-[#144A9C]"
                    >
                      Подставить в документ
                    </button>
                  </div>
                )}
              </div>

              {/* 5. Offline PII Redactor */}
              <div className={cardCls}>
                <div className="font-bold flex items-center gap-1.5">
                  <Shield className="h-4 w-4 text-[#185ABD]" />
                  <span>5. Офлайн-маскировка ПДн (Телефоны, Email, Карты, ИНН)</span>
                </div>
                <p className="text-[11px] opacity-80">
                  Локально без отправки в сеть находит и скрывает телефоны (+7/8), e-mail, номера банковских карт, СНИЛС и ИНН.
                </p>
                <button
                  type="button"
                  onClick={() => {
                    const res = redactPiiLocal(wordState.html);
                    if (res.stats.total === 0) {
                      onNotify('Конфиденциальные данные по шаблонам ПДн не найдены.');
                      return;
                    }
                    applyWordHtml(res.output);
                    onSwitchModule('word');
                    onNotify(`Скрыто объектов ПДн: ${res.stats.total} (тел: ${res.stats.phones}, email: ${res.stats.emails}, карт/ИНН: ${res.stats.cards + res.stats.innOrSnils}).`);
                  }}
                  className="inline-flex items-center gap-1.5 rounded bg-[#185ABD] px-3 py-1.5 font-semibold text-white hover:bg-[#144A9C]"
                >
                  <Shield className="h-3.5 w-3.5" />
                  <span>Скрыть ПДн в Word</span>
                </button>
              </div>

              {/* 6. Snapshot Diff + 7. Pomodoro Timer */}
              <div className={cardCls}>
                <div className="font-bold flex items-center gap-1.5">
                  <GitCompareArrows className="h-4 w-4 text-[#185ABD]" />
                  <span>6. Сравнение Diff со снимком</span>
                </div>
                {snapshots.length === 0 ? (
                  <p className="text-[11px] opacity-75">
                    Сначала сохраните снимок на вкладке «Версии и QR/UTM», чтобы видеть добавленные и удалённые строки.
                  </p>
                ) : (
                  <div className="space-y-2">
                    <select
                      value={diffSnapshotId || snapshots[0]?.id || ''}
                      onChange={(e) => setDiffSnapshotId(e.target.value)}
                      className={inputCls}
                    >
                      {snapshots.map((s) => (
                        <option key={s.id} value={s.id}>
                          {s.label} ({s.createdAt})
                        </option>
                      ))}
                    </select>
                    {activeDiff && (
                      <div className="max-h-28 overflow-y-auto rounded border border-current/15 p-2 text-[11px] space-y-1 font-mono">
                        <div className="font-sans font-semibold">
                          +{activeDiff.result.added} доб. / -{activeDiff.result.removed} удал. / {activeDiff.result.unchanged} без изм.
                        </div>
                        {activeDiff.result.lines
                          .filter((l) => l.kind !== 'same')
                          .slice(0, 8)
                          .map((l, idx) => (
                            <div
                              key={idx}
                              className={
                                l.kind === 'added'
                                  ? 'text-[#107C41]'
                                  : 'text-[#B91C1C] line-through'
                              }
                            >
                              {l.kind === 'added' ? '+ ' : '- '}
                              {l.text}
                            </div>
                          ))}
                      </div>
                    )}
                  </div>
                )}
              </div>

              {/* 7. Pomodoro Timer */}
              <div className={cardCls}>
                <div className="font-bold flex items-center gap-1.5">
                  <Clock className="h-4 w-4 text-[#185ABD]" />
                  <span>7. Таймер глубокой работы (Pomodoro 25:00)</span>
                </div>
                <div className="flex items-center justify-between gap-2">
                  <span className="font-mono text-2xl font-bold tabular-nums text-[#185ABD]">
                    {formatPomodoroClock(pomodoroSec)}
                  </span>
                  <div className="flex items-center gap-1.5">
                    <button
                      type="button"
                      onClick={() => setPomodoroRunning((r) => !r)}
                      className="inline-flex items-center gap-1 rounded bg-[#185ABD] px-2.5 py-1.5 font-semibold text-white hover:bg-[#144A9C]"
                    >
                      {pomodoroRunning ? <Square className="h-3 w-3" /> : <Play className="h-3 w-3" />}
                      <span>{pomodoroRunning ? 'Пауза' : 'Старт'}</span>
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        setPomodoroRunning(false);
                        setPomodoroSec(25 * 60);
                      }}
                      className="inline-flex items-center gap-1 rounded border border-[#CBD5E1] px-2.5 py-1.5 font-medium hover:bg-current/5"
                    >
                      <RotateCcw className="h-3 w-3" />
                      <span>Сброс</span>
                    </button>
                  </div>
                </div>
              </div>
            </div>
          )}

          {tab === 'excel' && (
            <div className="grid grid-cols-1 md:grid-cols-2 gap-3.5">
              {/* 8a. Loan Annuity Calculator */}
              <div className={cardCls}>
                <div className="font-bold flex items-center gap-1.5">
                  <Calculator className="h-4 w-4 text-[#107C41]" />
                  <span>8. График аннуитетного кредита (с формулами)</span>
                </div>
                <div className="grid grid-cols-3 gap-2">
                  <label className="space-y-0.5">
                    <span className="text-[10px] opacity-75">Сумма ₽</span>
                    <input value={loanPrincipal} onChange={(e) => setLoanPrincipal(e.target.value)} className={inputCls} />
                  </label>
                  <label className="space-y-0.5">
                    <span className="text-[10px] opacity-75">Ставка %</span>
                    <input value={loanRate} onChange={(e) => setLoanRate(e.target.value)} className={inputCls} />
                  </label>
                  <label className="space-y-0.5">
                    <span className="text-[10px] opacity-75">Месяцев</span>
                    <input value={loanMonths} onChange={(e) => setLoanMonths(e.target.value)} className={inputCls} />
                  </label>
                </div>
                <button
                  type="button"
                  onClick={() => {
                    const rows = buildLoanAnnuitySchedule(Number(loanPrincipal) || 1000000, Number(loanRate) || 15, Number(loanMonths) || 12);
                    applyExcelAddSheet('График_Кредита', rows);
                    onSwitchModule('excel');
                    onNotify('Создан новый лист Excel «График_Кредита» с живыми формулами PMT.');
                  }}
                  className="rounded bg-[#107C41] px-3 py-1.5 font-semibold text-white hover:bg-[#0D6535]"
                >
                  Создать лист кредита
                </button>
              </div>

              {/* 8b. Break-Even Sheet */}
              <div className={cardCls}>
                <div className="font-bold flex items-center gap-1.5">
                  <Activity className="h-4 w-4 text-[#107C41]" />
                  <span>8б. Точка безубыточности (Unit-экономика)</span>
                </div>
                <div className="grid grid-cols-3 gap-2">
                  <label className="space-y-0.5">
                    <span className="text-[10px] opacity-75">Цена ед.</span>
                    <input value={bePrice} onChange={(e) => setBePrice(e.target.value)} className={inputCls} />
                  </label>
                  <label className="space-y-0.5">
                    <span className="text-[10px] opacity-75">Перем. затр.</span>
                    <input value={beVarCost} onChange={(e) => setBeVarCost(e.target.value)} className={inputCls} />
                  </label>
                  <label className="space-y-0.5">
                    <span className="text-[10px] opacity-75">Пост. затр.</span>
                    <input value={beFixedCost} onChange={(e) => setBeFixedCost(e.target.value)} className={inputCls} />
                  </label>
                </div>
                <button
                  type="button"
                  onClick={() => {
                    const rows = buildMarginBreakEvenSheet(Number(bePrice) || 4500, Number(beVarCost) || 1800, Number(beFixedCost) || 270000);
                    applyExcelAddSheet('Безубыточность', rows);
                    onSwitchModule('excel');
                    onNotify('Создан лист «Безубыточность» для анализа прибыли.');
                  }}
                  className="rounded bg-[#107C41] px-3 py-1.5 font-semibold text-white hover:bg-[#0D6535]"
                >
                  Создать лист безубыточности
                </button>
              </div>

              {/* 9. Synthetic Business Dataset */}
              <div className={cardCls}>
                <div className="font-bold flex items-center gap-1.5">
                  <Table2 className="h-4 w-4 text-[#107C41]" />
                  <span>9. Генератор B2B-данных (для Pivot / SQL / BI)</span>
                </div>
                <div className="flex items-center gap-2">
                  <select
                    value={synthRows}
                    onChange={(e) => setSynthRows(e.target.value)}
                    className={`${inputCls} min-w-0 flex-1`}
                  >
                    <option value="25">25 строк продаж (B2B)</option>
                    <option value="50">50 строк продаж (B2B)</option>
                    <option value="100">100 строк продаж (B2B)</option>
                  </select>
                  <button
                    type="button"
                    onClick={() => {
                      const rows = generateSyntheticBusinessDataset(Number(synthRows) || 30);
                      applyExcelAddSheet(`Продажи_B2B_${synthRows}`, rows);
                      onSwitchModule('excel');
                      onNotify(`Создан лист Excel на ${synthRows} строк с формулами плана/факта.`);
                    }}
                    className="rounded bg-[#107C41] px-3 py-1.5 font-semibold text-white hover:bg-[#0D6535] whitespace-nowrap shrink-0"
                  >
                    Сгенерировать
                  </button>
                </div>
              </div>

              {/* 10. Formula Health Audit */}
              <div className={cardCls}>
                <div className="flex items-center justify-between gap-2">
                  <span className="font-bold flex items-center gap-1.5">
                    <AlertTriangle className="h-4 w-4 text-[#107C41]" />
                    <span>10. Аудит формул листа ({excelAudit.formulaCount})</span>
                  </span>
                  <span className="text-[11px] font-semibold">
                    Ошибок: {excelAudit.errorCount} · Замечаний: {excelAudit.issues.length}
                  </span>
                </div>
                {excelAudit.issues.length === 0 ? (
                  <div className="flex items-center gap-1.5 text-[11px] text-[#107C41]">
                    <CheckCircle2 className="h-3.5 w-3.5" />
                    <span>На активном листе «{activeSheet?.name}» ошибок в формулах не найдено.</span>
                  </div>
                ) : (
                  <div className="space-y-1.5">
                    <div className="max-h-24 overflow-y-auto space-y-1 text-[11px]">
                      {excelAudit.issues.slice(0, 6).map((iss) => (
                        <div key={`${iss.cell}-${iss.kind}`}>
                          <strong>{iss.cell}:</strong> {iss.message}
                        </div>
                      ))}
                    </div>
                    <button
                      type="button"
                      onClick={() => {
                        if (!activeSheet) return;
                        const nextGrid = { ...activeSheet.grid };
                        let wrapped = 0;
                        for (const iss of excelAudit.issues) {
                          if (iss.kind === 'formula-error' || iss.kind === 'missing-iferror') {
                            nextGrid[iss.cell] = wrapFormulaWithIferror(iss.rawValue, '0');
                            wrapped += 1;
                          }
                        }
                        if (wrapped > 0) {
                          applyExcelUpdateActiveGrid(nextGrid);
                          onNotify(`Обёрнуто в защиту IFERROR(..., 0): ${wrapped} формул.`);
                        }
                      }}
                      className="rounded bg-[#107C41] px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-[#0D6535]"
                    >
                      Защитить формулы через IFERROR
                    </button>
                  </div>
                )}
              </div>

              {/* 11. Batch Case / Trim / Clean Numbers */}
              <div className={cardCls}>
                <div className="font-bold">11. Пакетная очистка текста и чисел</div>
                <div className="flex flex-wrap gap-1.5">
                  {(
                    [
                      { m: 'trim', label: 'Убрать пробелы' },
                      { m: 'clean-numbers', label: 'Очистить числа' },
                      { m: 'title', label: 'С Заглавной' },
                      { m: 'upper', label: 'ПРОПИСНЫЕ' },
                      { m: 'lower', label: 'строчные' },
                    ] as Array<{ m: GridTransformMode; label: string }>
                  ).map((btn) => (
                    <button
                      key={btn.m}
                      type="button"
                      onClick={() => {
                        if (!activeSheet) return;
                        const res = transformGridCaseOrTrim(activeSheet.grid, btn.m);
                        applyExcelUpdateActiveGrid(res.nextGrid);
                        onNotify(`Обновлено ячеек: ${res.changedCount}.`);
                      }}
                      className="rounded border border-[#107C41]/40 bg-white px-2.5 py-1 text-[11px] font-medium text-[#107C41] hover:bg-[#ECFDF5]"
                    >
                      {btn.label}
                    </button>
                  ))}
                </div>
              </div>

              {/* 12. RegEx Find & Replace */}
              <div className={cardCls}>
                <div className="font-bold">12. RegEx Поиск и замена по ячейкам</div>
                <div className="grid grid-cols-2 gap-2">
                  <input
                    value={regexPattern}
                    onChange={(e) => setRegexPattern(e.target.value)}
                    placeholder="Шаблон (напр. \bООО\b)"
                    className={inputCls}
                  />
                  <input
                    value={regexReplace}
                    onChange={(e) => setRegexReplace(e.target.value)}
                    placeholder="Заменить на..."
                    className={inputCls}
                  />
                </div>
                <button
                  type="button"
                  disabled={!regexPattern.trim()}
                  onClick={() => {
                    if (!activeSheet) return;
                    try {
                      const res = regexFindReplaceGrid(activeSheet.grid, regexPattern, regexReplace);
                      applyExcelUpdateActiveGrid(res.nextGrid);
                      onNotify(`RegEx замен выполнено: ${res.replacedCount}.`);
                    } catch {
                      onNotify('Некорректное регулярное выражение.');
                    }
                  }}
                  className="rounded bg-[#107C41] px-3 py-1.5 font-semibold text-white hover:bg-[#0D6535] disabled:opacity-50"
                >
                  Выполнить RegEx-замену
                </button>
              </div>

              {/* 13. ABC Analysis */}
              <div className={cardCls}>
                <div className="font-bold">13. ABC-анализ листа (A 80% / B 15% / C 5%)</div>
                <div className="grid grid-cols-2 gap-2">
                  <select
                    value={abcLabelCol}
                    onChange={(e) => setAbcLabelCol(Number(e.target.value))}
                    className={inputCls}
                  >
                    {excelHeaders.map((h) => (
                      <option key={h.idx} value={h.idx}>
                        Позиция: {h.label}
                      </option>
                    ))}
                  </select>
                  <select
                    value={abcValueCol}
                    onChange={(e) => setAbcValueCol(Number(e.target.value))}
                    className={inputCls}
                  >
                    {excelHeaders.map((h) => (
                      <option key={h.idx} value={h.idx}>
                        Сумма: {h.label}
                      </option>
                    ))}
                  </select>
                </div>
                <button
                  type="button"
                  onClick={() => {
                    if (!activeSheet) return;
                    const records: Array<Record<string, string>> = [];
                    const lblKey = `${colIndexToLetter(abcLabelCol)}1`;
                    const valKey = `${colIndexToLetter(abcValueCol)}1`;
                    const lblName = activeSheet.grid[lblKey] || 'Позиция';
                    const valName = activeSheet.grid[valKey] || 'Сумма';
                    for (let r = 2; r <= 200; r += 1) {
                      const l = evaluateCellValue(`${colIndexToLetter(abcLabelCol)}${r}`, activeSheet.grid, new Set());
                      const v = evaluateCellValue(`${colIndexToLetter(abcValueCol)}${r}`, activeSheet.grid, new Set());
                      if (l.trim() && v.trim()) {
                        records.push({ [lblName]: l, [valName]: v });
                      }
                    }
                    const sheetRows = computeAbcAnalysisSheet(records, lblName, valName);
                    applyExcelAddSheet('ABC_Анализ', sheetRows);
                    onSwitchModule('excel');
                    onNotify(`Создан лист «ABC_Анализ» (${Math.max(0, sheetRows.length - 1)} позиций).`);
                  }}
                  className="rounded bg-[#107C41] px-3 py-1.5 font-semibold text-white hover:bg-[#0D6535]"
                >
                  Рассчитать ABC на новый лист
                </button>
              </div>

              {/* 14. Import Markdown/HTML Table */}
              <div className={cardCls}>
                <div className="font-bold">14. Импорт таблицы из Markdown / HTML</div>
                <textarea
                  rows={3}
                  value={pasteTableRaw}
                  onChange={(e) => setPasteTableRaw(e.target.value)}
                  className={`${inputCls} font-mono`}
                />
                <button
                  type="button"
                  onClick={() => {
                    const rows = parseHtmlOrMarkdownTableToGrid(pasteTableRaw);
                    if (rows.length === 0) {
                      onNotify('Таблица не распознана. Вставьте Markdown (с |) или HTML <table>.');
                      return;
                    }
                    applyExcelAddSheet('Импорт_Таблицы', rows);
                    onSwitchModule('excel');
                    onNotify(`Таблица (${rows.length} строк) импортирована на новый лист Excel.`);
                  }}
                  className="rounded bg-[#107C41] px-3 py-1.5 font-semibold text-white hover:bg-[#0D6535]"
                >
                  Импортировать в Excel
                </button>
              </div>
            </div>
          )}

          {tab === 'slides' && (
            <div className="grid grid-cols-1 md:grid-cols-2 gap-3.5">
              {/* 15. Slide Deck Linter */}
              <div className={`${cardCls} md:col-span-2`}>
                <div className="flex items-center justify-between gap-2">
                  <span className="font-bold flex items-center gap-1.5">
                    <CheckCircle2 className="h-4 w-4 text-[#C43E1C]" />
                    <span>15. Аудитор презентации (Slide Linter)</span>
                  </span>
                  <span className="font-mono text-sm font-bold text-[#C43E1C]">
                    Оценка качества: {slideLint.score} / 100
                  </span>
                </div>
                <div className="max-h-40 overflow-y-auto space-y-1.5">
                  {slideLint.items.map((item) => (
                    <div
                      key={item.index}
                      className="rounded border border-current/15 px-2.5 py-1.5 text-[11px]"
                    >
                      <div className="flex items-center justify-between font-semibold">
                        <span>
                          Слайд {item.index + 1}: {item.title}
                        </span>
                        <span className={item.status === 'ok' ? 'text-[#107C41]' : 'text-[#B45309]'}>
                          {item.wordCount} слов · {item.status === 'ok' ? 'Отлично' : `${item.issues.length} совет(а)`}
                        </span>
                      </div>
                      {item.issues.length > 0 && (
                        <div className="mt-0.5 opacity-80">{item.issues.join(' · ')}</div>
                      )}
                    </div>
                  ))}
                </div>
              </div>

              {/* 16. Presenter Handout -> Word */}
              <div className={cardCls}>
                <div className="font-bold flex items-center gap-1.5">
                  <FileText className="h-4 w-4 text-[#C43E1C]" />
                  <span>16. Раздаточный материал спикера (Slides → Word)</span>
                </div>
                <p className="text-[11px] opacity-80">
                  Собирает все слайды и заметки докладчика в структурированный печатный документ OmniWord.
                </p>
                <button
                  type="button"
                  onClick={() => {
                    const html = buildPresenterHandoutHtml(slidesState.title, slidesState.slides);
                    applyWordHtml(html, `${slidesState.title}_Handout.docx`);
                    onSwitchModule('word');
                    onNotify(`Раздаточный материал (${slidesState.slides.length} слайдов) открыт в OmniWord.`);
                  }}
                  className="rounded bg-[#C43E1C] px-3 py-1.5 font-semibold text-white hover:bg-[#A63417]"
                >
                  Собрать Handout в Word
                </button>
              </div>

              {/* 17. 2x2 Matrix Slide Builder */}
              <div className={cardCls}>
                <div className="font-bold flex items-center gap-1.5">
                  <Grid2x2 className="h-4 w-4 text-[#C43E1C]" />
                  <span>17. Конструктор Матрицы 2×2 (BCG / Приоритеты)</span>
                </div>
                <input
                  value={matrixTitle}
                  onChange={(e) => setMatrixTitle(e.target.value)}
                  placeholder="Заголовок матрицы"
                  className={inputCls}
                />
                <div className="grid grid-cols-2 gap-1.5">
                  <input value={matrixQ1} onChange={(e) => setMatrixQ1(e.target.value)} placeholder="1. Быстро/Важно" className={inputCls} />
                  <input value={matrixQ2} onChange={(e) => setMatrixQ2(e.target.value)} placeholder="2. Долго/Важно" className={inputCls} />
                  <input value={matrixQ3} onChange={(e) => setMatrixQ3(e.target.value)} placeholder="3. Быстро/Вторично" className={inputCls} />
                  <input value={matrixQ4} onChange={(e) => setMatrixQ4(e.target.value)} placeholder="4. Долго/Вторично" className={inputCls} />
                </div>
                <button
                  type="button"
                  onClick={() => {
                    const sl = buildMatrix2x2Slide({
                      title: matrixTitle,
                      q1: matrixQ1,
                      q2: matrixQ2,
                      q3: matrixQ3,
                      q4: matrixQ4,
                    });
                    applySlidesAppend(sl);
                    onSwitchModule('powerpoint');
                    onNotify('Слайд «Матрица 2×2» добавлен в презентацию.');
                  }}
                  className="rounded bg-[#C43E1C] px-3 py-1.5 font-semibold text-white hover:bg-[#A63417]"
                >
                  Добавить слайд Матрица 2×2
                </button>
              </div>
            </div>
          )}

          {tab === 'workspace' && (
            <div className="grid grid-cols-1 md:grid-cols-2 gap-3.5">
              {/* 18. vCard QR & UTM Builder */}
              <div className={cardCls}>
                <div className="font-bold flex items-center gap-1.5">
                  <QrCode className="h-4 w-4 text-[#185ABD]" />
                  <span>18. Цифровая визитка vCard 3.0 (QR) и UTM-ссылки</span>
                </div>
                <div className="grid grid-cols-2 gap-2">
                  <input value={vcName} onChange={(e) => setVcName(e.target.value)} placeholder="ФИО" className={inputCls} />
                  <input value={vcOrg} onChange={(e) => setVcOrg(e.target.value)} placeholder="Компания" className={inputCls} />
                  <input value={vcPhone} onChange={(e) => setVcPhone(e.target.value)} placeholder="Телефон" className={inputCls} />
                  <input value={vcEmail} onChange={(e) => setVcEmail(e.target.value)} placeholder="Email" className={inputCls} />
                </div>
                <div className="flex flex-wrap items-center gap-2">
                  <button
                    type="button"
                    onClick={() => void handleGenerateVCardQr()}
                    className="rounded bg-[#185ABD] px-3 py-1.5 font-semibold text-white hover:bg-[#144A9C]"
                  >
                    Создать QR-визитку
                  </button>
                  {vcQrUrl && (
                    <button
                      type="button"
                      onClick={() => {
                        appendWordHtml(`<p><img src="${vcQrUrl}" alt="vCard QR" /></p><p><strong>${vcName}</strong> — ${vcOrg} (${vcPhone}, ${vcEmail})</p>`);
                        onSwitchModule('word');
                        onNotify('QR-визитка вставлена в Word.');
                      }}
                      className="rounded border border-[#185ABD] px-2.5 py-1.5 font-semibold text-[#185ABD] hover:bg-[#EFF6FF]"
                    >
                      Вставить в Word
                    </button>
                  )}
                </div>
                {vcQrUrl && (
                  <img src={vcQrUrl} alt="QR vCard 3.0" className="h-28 w-28 rounded border border-[#CBD5E1] bg-white p-1" />
                )}

                <div className="border-t border-current/10 pt-2 space-y-1.5">
                  <div className="text-[11px] font-semibold">Конструктор UTM-ссылки</div>
                  <div className="grid grid-cols-2 gap-1.5">
                    <input value={utmBase} onChange={(e) => setUtmBase(e.target.value)} placeholder="URL" className={inputCls} />
                    <input value={utmSource} onChange={(e) => setUtmSource(e.target.value)} placeholder="utm_source" className={inputCls} />
                    <input value={utmMedium} onChange={(e) => setUtmMedium(e.target.value)} placeholder="utm_medium" className={inputCls} />
                    <input value={utmCampaign} onChange={(e) => setUtmCampaign(e.target.value)} placeholder="utm_campaign" className={inputCls} />
                  </div>
                  <button
                    type="button"
                    onClick={() => {
                      try {
                        const finalUrl = buildUtmUrl({
                          baseUrl: utmBase,
                          source: utmSource,
                          medium: utmMedium,
                          campaign: utmCampaign,
                        });
                        void navigator.clipboard?.writeText(finalUrl);
                        onNotify(`UTM-ссылка скопирована: ${finalUrl}`);
                      } catch {
                        onNotify('Укажите корректный базовый URL.');
                      }
                    }}
                    className="inline-flex items-center gap-1 rounded border border-[#CBD5E1] px-2.5 py-1 font-medium hover:bg-current/5"
                  >
                    <ClipboardCopy className="h-3 w-3" />
                    <span>Скопировать UTM-ссылку</span>
                  </button>
                </div>
              </div>

              {/* 19. Workspace Snapshots Timeline */}
              <div className={cardCls}>
                <div className="font-bold flex items-center gap-1.5">
                  <Archive className="h-4 w-4 text-[#185ABD]" />
                  <span>19. Книга версий всего пакета (Word + Excel + Slides)</span>
                </div>
                <div className="flex items-center gap-1.5">
                  <input
                    value={snapshotLabel}
                    onChange={(e) => setSnapshotLabel(e.target.value)}
                    placeholder="Название контрольной точки (напр. Перед правкой)"
                    className={inputCls}
                  />
                  <button
                    type="button"
                    onClick={() => {
                      const rec: WorkspaceSnapshotRecord = {
                        id: `ws-${Date.now()}`,
                        label: snapshotLabel.trim() || `Версия ${snapshots.length + 1}`,
                        createdAt: new Date().toLocaleTimeString('ru-RU', { hour: '2-digit', minute: '2-digit' }),
                        wordTitle: wordState.title,
                        wordHtml: wordState.html,
                        excelTitle: excelState.title,
                        excelSheetsJson: JSON.stringify(excelState.sheets),
                        slidesTitle: slidesState.title,
                        slidesJson: JSON.stringify(slidesState.slides),
                      };
                      const next = saveWorkspaceSnapshot(rec);
                      setSnapshots(next);
                      setSnapshotLabel('');
                      onNotify(`Снимок всего пакета «${rec.label}» сохранён.`);
                    }}
                    className="rounded bg-[#185ABD] px-3 py-1.5 font-semibold text-white hover:bg-[#144A9C] whitespace-nowrap shrink-0"
                  >
                    Сохранить
                  </button>
                </div>

                <div className="max-h-56 overflow-y-auto space-y-1.5">
                  {snapshots.length === 0 ? (
                    <p className="text-[11px] opacity-75">
                      Пока нет сохранённых снимков. Нажмите «Сохранить», чтобы зафиксировать состояние всех 3 редакторов.
                    </p>
                  ) : (
                    snapshots.map((snap) => (
                      <div
                        key={snap.id}
                        className="flex items-center justify-between gap-2 rounded border border-current/15 px-2.5 py-1.5 text-[11px]"
                      >
                        <div className="min-w-0">
                          <div className="font-semibold truncate">{snap.label}</div>
                          <div className="text-[10px] opacity-75 truncate">
                            {snap.createdAt} · {snap.wordTitle}
                          </div>
                        </div>
                        <div className="flex items-center gap-1 shrink-0">
                          <button
                            type="button"
                            onClick={() => {
                              applyWordHtml(snap.wordHtml, snap.wordTitle);
                              try {
                                const parsedSheets = JSON.parse(snap.excelSheetsJson) as ExcelSheetData[];
                                if (Array.isArray(parsedSheets) && parsedSheets.length > 0) {
                                  applyFullExcelWorkbook(snap.excelTitle, parsedSheets);
                                }
                                const parsedSlides = JSON.parse(snap.slidesJson) as SlideDocumentItem[];
                                if (Array.isArray(parsedSlides) && parsedSlides.length > 0) {
                                  applyFullSlidesDeck(snap.slidesTitle, parsedSlides);
                                }
                              } catch {
                                // ignore partial parse errors
                              }
                              onNotify(`Восстановлена версия «${snap.label}» для Word, Excel и Slides.`);
                            }}
                            className="rounded bg-[#107C41] px-2 py-1 text-[10px] font-semibold text-white hover:bg-[#0D6535]"
                          >
                            Восстановить
                          </button>
                          <button
                            type="button"
                            onClick={() => setSnapshots(deleteWorkspaceSnapshot(snap.id))}
                            aria-label={`Удалить снимок ${snap.label}`}
                            className="rounded p-1 text-[#B91C1C] hover:bg-[#FEF2F2]"
                          >
                            <Trash2 className="h-3 w-3" />
                          </button>
                        </div>
                      </div>
                    ))
                  )}
                </div>

                <div className="rounded border border-current/15 p-2 text-[11px] opacity-85">
                  <strong>20. Умный калькулятор в Ctrl+K:</strong> введите в палитре <code className="font-mono">100 USD в RUB</code>, <code className="font-mono">15% от 240000</code> или <code className="font-mono">120 км в миль</code> для мгновенного расчёта.
                </div>
              </div>
            </div>
          )}
        </div>
      </div>
    </div>
  );
}
