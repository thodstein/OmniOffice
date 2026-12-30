import { FileSpreadsheet, FileText, LayoutTemplate, Presentation, X } from 'lucide-react';
import type { ExcelSheetData, SlideDocumentItem } from '../utils/openXmlCodecs';

export interface WordTemplatePreset {
  id: string;
  title: string;
  subtitle: string;
  docTitle: string;
  html: string;
}

export interface ExcelTemplatePreset {
  id: string;
  title: string;
  subtitle: string;
  workbookTitle: string;
  sheets: ExcelSheetData[];
}

export interface SlidesTemplatePreset {
  id: string;
  title: string;
  subtitle: string;
  deckTitle: string;
  slides: SlideDocumentItem[];
}

export const WORD_TEMPLATE_PRESETS: WordTemplatePreset[] = [
  {
    id: 'word-proposal',
    title: 'Коммерческое предложение',
    subtitle: 'С полями подстановки {{Компания}}, {{Сумма}}, таблицей этапов и подписью',
    docTitle: 'Коммерческое_предложение',
    html: `<h1>Коммерческое предложение для {{Компания}}</h1>
<p><strong>Дата:</strong> {{Дата}} &nbsp;|&nbsp; <strong>Кому:</strong> {{Директор}}</p>
<p>Предлагаем внедрение локальной корпоративной платформы <strong>OmniOffice</strong> на базе Rust + Tauri v2 для рабочих станций Windows и мобильных устройств Android с полной автономностью.</p>
<h2>1. Состав поставки и стоимость</h2>
<table>
  <tbody>
    <tr><th>Этап</th><th>Результат</th><th>Срок</th><th>Стоимость</th></tr>
    <tr><td>Этап 1. Пилот</td><td>Сборка .exe / .apk, настройка шаблонов</td><td>5 дней</td><td>120 000 ₽</td></tr>
    <tr><td>Этап 2. Внедрение ИИ</td><td>Подключение Gemini Free / локального Ollama</td><td>5 дней</td><td>95 000 ₽</td></tr>
    <tr><td><strong>Итого по проекту</strong></td><td><strong>Готовый комплекс под ключ</strong></td><td><strong>10 дней</strong></td><td><strong>{{Сумма}}</strong></td></tr>
  </tbody>
</table>
<h2>2. Условия и гарантии</h2>
<ul><li>Полная передача исходного кода и инструкций сборки.</li><li>Отсутствие ежемесячных лицензионных отчислений.</li></ul>`,
  },
  {
    id: 'word-contract',
    title: 'Договор оказания услуг',
    subtitle: 'Структурированный юридический бланк с реквизитами сторон',
    docTitle: 'Договор_услуг',
    html: `<h1>ДОГОВОР ОКАЗАНИЯ УСЛУГ № 14/2026</h1>
<p>г. Москва &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; {{Дата}}</p>
<p><strong>{{Компания}}</strong>, именуемое в дальнейшем «Заказчик», в лице {{Директор}}, с одной стороны, и Исполнитель, с другой стороны, заключили настоящий Договор о нижеследующем:</p>
<h2>1. Предмет договора</h2>
<p>1.1. Исполнитель обязуется выполнить разработку и настройку программного обеспечения, а Заказчик обязуется принять и оплатить результат в размере <strong>{{Сумма}}</strong>.</p>
<h2>2. Сроки и порядок сдачи-приёмки</h2>
<p>2.1. Результат передаётся по Акту сдачи-приёмки в электронном формате .docx и .pdf.</p>
<h2>3. Реквизиты и подписи сторон</h2>
<table><tbody><tr><th>Заказчик</th><th>Исполнитель</th></tr><tr><td>{{Компания}}<br/>{{Директор}}<br/><br/>Подпись: __________</td><td>ИП / ООО Исполнитель<br/><br/><br/>Подпись: __________</td></tr></tbody></table>`,
  },
  {
    id: 'word-meeting',
    title: 'Протокол совещания',
    subtitle: 'Повестка, принятые решения и чек-лист поручений',
    docTitle: 'Протокол_совещания',
    html: `<h1>Протокол рабочего совещания</h1>
<p><strong>Дата:</strong> {{Дата}} &nbsp;|&nbsp; <strong>Организация:</strong> {{Компания}} &nbsp;|&nbsp; <strong>Председатель:</strong> {{Директор}}</p>
<h2>1. Принятые решения</h2>
<ol><li>Утвердить архитектуру Rust + Tauri v2 для релизов Windows и Android.</li><li>Запустить внутреннее тестирование формульного движка (130+ функций Excel).</li></ol>
<h2>2. План поручений</h2>
<table><tbody><tr><th>Задача</th><th>Ответственный</th><th>Срок</th><th>Статус</th></tr><tr><td>Финализировать сборку .exe</td><td>Инженерия</td><td>Пятница</td><td>В работе</td></tr><tr><td>Проверить APK на Android</td><td>QA</td><td>Понедельник</td><td>Запланировано</td></tr></tbody></table>`,
  },
];

export const EXCEL_TEMPLATE_PRESETS: ExcelTemplatePreset[] = [
  {
    id: 'excel-loan',
    title: 'Кредитный калькулятор (PMT / IPMT / PPMT)',
    subtitle: 'Аннуитетный расчёт с разбивкой процентов и тела долга',
    workbookTitle: 'Кредитный_Калькулятор',
    sheets: [
      {
        id: 'sheet-loan',
        name: 'Калькулятор PMT',
        grid: {
          A1: 'Параметр кредита',
          B1: 'Значение',
          C1: 'Пояснение',
          A2: 'Сумма кредита (₽)',
          B2: '1000000',
          C2: 'Тело займа (PV)',
          A3: 'Годовая ставка',
          B3: '0.16',
          C3: '16% годовых',
          A4: 'Срок (месяцев)',
          B4: '24',
          C4: 'Количество периодов (NPER)',
          A5: 'Ежемесячный платёж',
          B5: '=ROUND(PMT(B3/12, B4, -B2), 2)',
          C5: 'Формула PMT',
          A6: 'Проценты за 1-й месяц',
          B6: '=ROUND(IPMT(B3/12, 1, B4, -B2), 2)',
          C6: 'Формула IPMT',
          A7: 'Основной долг (1-й мес.)',
          B7: '=ROUND(PPMT(B3/12, 1, B4, -B2), 2)',
          C7: 'Формула PPMT',
          A8: 'Общая сумма выплат',
          B8: '=ROUND(B5*B4, 2)',
          C8: 'Всего за срок',
          A9: 'Переплата по процентам',
          B9: '=ROUND(B8-B2, 2)',
          C9: 'Переплата в рублях',
          A10: 'Эффективная ставка',
          B10: '=ROUND(EFFECT(B3, 12)*100, 2)',
          C10: '% годовых (EFFECT)',
        },
      },
    ],
  },
  {
    id: 'excel-saas',
    title: 'Финмодель SaaS (NPV / IRR / FORECAST)',
    subtitle: 'Прогноз выручки по кварталам, маржинальность и IRR',
    workbookTitle: 'Финмодель_SaaS',
    sheets: [
      {
        id: 'sheet-saas',
        name: 'Финмодель',
        grid: {
          A1: 'Период',
          B1: 'Номер',
          C1: 'Выручка (₽)',
          D1: 'Расходы (₽)',
          E1: 'Денежный поток',
          F1: 'Рентабельность %',
          A2: 'Старт (Q0)',
          B2: '0',
          C2: '0',
          D2: '800000',
          E2: '=C2-D2',
          F2: '0',
          A3: 'Q1 2026',
          B3: '1',
          C3: '420000',
          D3: '210000',
          E3: '=C3-D3',
          F3: '=ROUND(E3/C3*100, 1)',
          A4: 'Q2 2026',
          B4: '2',
          C4: '680000',
          D4: '260000',
          E4: '=C4-D4',
          F4: '=ROUND(E4/C4*100, 1)',
          A5: 'Q3 2026',
          B5: '3',
          C5: '940000',
          D5: '310000',
          E5: '=C5-D5',
          F5: '=ROUND(E5/C5*100, 1)',
          A6: 'Q4 2026',
          B6: '4',
          C6: '1250000',
          D6: '360000',
          E6: '=C6-D6',
          F6: '=ROUND(E6/C6*100, 1)',
          A7: 'ИТОГО / IRR',
          B7: '=COUNT(C3:C6)',
          C7: '=SUM(C3:C6)',
          D7: '=SUM(D2:D6)',
          E7: '=SUM(E2:E6)',
          F7: '=TEXT(IRR(E2:E6), "0.0%")',
          A8: 'Прогноз Q1 2027',
          B8: '5',
          C8: '=ROUND(FORECAST(5, C3:C6, B3:B6), 0)',
          D8: '=ROUND(FORECAST(5, D3:D6, B3:B6), 0)',
          E8: '=C8-D8',
          F8: '=ROUND(CORREL(B3:B6, C3:C6), 3)',
        },
      },
    ],
  },
  {
    id: 'excel-sales-kpi',
    title: 'KPI Отдела продаж (RANK / IFS / SUMPRODUCT)',
    subtitle: 'Рейтинг менеджеров, бонусы по грейдам и взвешенный план',
    workbookTitle: 'KPI_Отдела_Продаж',
    sheets: [
      {
        id: 'sheet-sales',
        name: 'KPI Продажи',
        grid: {
          A1: 'Менеджер',
          B1: 'Сделки',
          C1: 'Средний чек',
          D1: 'Выручка',
          E1: 'Место (RANK)',
          F1: 'Грейд (IFS)',
          A2: 'А. Смирнов',
          B2: '14',
          C2: '45000',
          D2: '=B2*C2',
          E2: '=RANK(D2, D2:D5)',
          F2: '=IFS(D2>=600000, "Топ", D2>=400000, "Норма", TRUE, "Рост")',
          A3: 'Е. Волкова',
          B3: '18',
          C3: '52000',
          D3: '=B3*C3',
          E3: '=RANK(D3, D2:D5)',
          F3: '=IFS(D3>=600000, "Топ", D3>=400000, "Норма", TRUE, "Рост")',
          A4: 'Д. Орлов',
          B4: '9',
          C4: '38000',
          D4: '=B4*C4',
          E4: '=RANK(D4, D2:D5)',
          F4: '=IFS(D4>=600000, "Топ", D4>=400000, "Норма", TRUE, "Рост")',
          A5: 'М. Козлова',
          B5: '12',
          C5: '49000',
          D5: '=B5*C5',
          E5: '=RANK(D5, D2:D5)',
          F5: '=IFS(D5>=600000, "Топ", D5>=400000, "Норма", TRUE, "Рост")',
          A6: 'ИТОГО (SUMPRODUCT)',
          B6: '=SUM(B2:B5)',
          C6: '=ROUND(AVERAGE(C2:C5), 0)',
          D6: '=SUMPRODUCT(B2:B5, C2:C5)',
          E6: '=MAX(D2:D5)',
          F6: '=COUNTIF(F2:F5, "Топ")',
        },
      },
    ],
  },
];

export const SLIDES_TEMPLATE_PRESETS: SlidesTemplatePreset[] = [
  {
    id: 'slides-pitch',
    title: 'Питч-дек продукта (4 слайда)',
    subtitle: 'Проблема, решение, метрики KPI и план роста',
    deckTitle: 'Питч_Дек_Продукта',
    slides: [
      {
        id: 'p-1',
        title: 'OmniOffice — Офис нового поколения',
        subtitle: 'Нативная скорость Rust + встроенный ИИ Copilot',
        body: '• Работает локально на Windows и Android\n• 130+ формул Excel и полные форматы .docx / .xlsx / .pptx\n• Гибридный ИИ: Gemini Free Tier, Ollama и Windows AI',
        layout: 'title',
        transition: 'fade',
      },
      {
        id: 'p-2',
        title: 'Ключевые показатели эффективности',
        subtitle: 'Сравнение с тяжёлыми облачными пакетами',
        body: '45 МБ | Потребление RAM на Windows\n130+ | Поддерживаемых формул Excel\n3 движка | Gemini + Ollama + Windows AI\n0 ₽ | Обязательных подписок',
        layout: 'metrics',
        transition: 'slide',
      },
      {
        id: 'p-3',
        title: 'Сравнение архитектуры',
        subtitle: 'Почему нативный Rust + гибридный ИИ выигрывает',
        body: 'Традиционные пакеты: 600–1200 МБ ОЗУ, привязка к облаку, платный Copilot | OmniOffice: ~45 МБ ОЗУ, локальные файлы + бесплатный Gemini / Ollama',
        layout: 'two-col',
        transition: 'zoom',
      },
      {
        id: 'p-4',
        title: 'Следующие шаги',
        subtitle: 'План развёртывания за 14 дней',
        body: '• Неделя 1: сборка Windows (.exe) и Android (.apk)\n• Неделя 2: подключение корпоративных шаблонов и локальных моделей\n• Контакты: команда разработки OmniOffice',
        layout: 'bullets',
        transition: 'fade',
      },
    ],
  },
  {
    id: 'slides-quarterly',
    title: 'Квартальный отчёт руководству (3 слайда)',
    subtitle: 'Итоги квартала, финансовые KPI и цели следующего периода',
    deckTitle: 'Квартальный_Отчёт',
    slides: [
      {
        id: 'q-1',
        title: 'Итоги IV квартала 2026',
        subtitle: 'Операционные и финансовые результаты',
        body: '• Выполнение плана выручки на 114%\n• Снижение операционных издержек на 9,2%\n• Запуск мобильной версии Android',
        layout: 'title',
        transition: 'fade',
      },
      {
        id: 'q-2',
        title: 'Финансовые KPI квартала',
        subtitle: 'Данные синхронизированы с OmniExcel',
        body: '+114% | Выполнение плана выручки\n20 400 ₽ | Экономия операционного бюджета\n99,9% | Доступность локальных рабочих мест\n18,4% | Чистая операционная маржа',
        layout: 'metrics',
        transition: 'slide',
      },
      {
        id: 'q-3',
        title: 'Фокус на следующий квартал',
        subtitle: 'Ключевые приоритеты команды',
        body: '• Масштабирование корпоративных внедрений\n• Расширение библиотеки отраслевых шаблонов\n• Автоматизация отчётности через ИИ-ассистента',
        layout: 'bullets',
        transition: 'fade',
      },
    ],
  },
];

interface TemplateGalleryModalProps {
  open: boolean;
  onClose: () => void;
  onApplyWordTemplate: (tpl: WordTemplatePreset) => void;
  onApplyExcelTemplate: (tpl: ExcelTemplatePreset) => void;
  onApplySlidesTemplate: (tpl: SlidesTemplatePreset) => void;
}

export function TemplateGalleryModal({
  open,
  onClose,
  onApplyWordTemplate,
  onApplyExcelTemplate,
  onApplySlidesTemplate,
}: TemplateGalleryModalProps) {
  if (!open) return null;

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-label="Галерея шаблонов OmniOffice"
      onClick={onClose}
      className="fixed inset-0 z-50 flex items-center justify-center bg-[#0F172A]/60 p-4 backdrop-blur-xs"
    >
      <div
        onClick={(e) => e.stopPropagation()}
        className="flex max-h-[86vh] w-full max-w-4xl flex-col overflow-hidden rounded-xl border border-[#CBD5E1] dark:border-[#334155] bg-white dark:bg-[#1E293B] text-[#1E2430] dark:text-[#F1F5F9] shadow-2xl"
      >
        <div className="flex items-center justify-between border-b border-[#E2E8F0] dark:border-[#334155] bg-[#F8FAFC] dark:bg-[#0F172A] px-4 py-3">
          <div className="flex items-center gap-2">
            <LayoutTemplate className="h-4 w-4 text-[#185ABD] dark:text-[#60A5FA]" />
            <h2 className="text-sm font-bold">Галерея готовых шаблонов OmniOffice</h2>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Закрыть галерею шаблонов"
            className="rounded p-1 text-[#525C6E] dark:text-[#94A3B8] hover:bg-[#E2E8F0] dark:hover:bg-[#334155]"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="flex-1 overflow-y-auto p-4 space-y-5">
          <section>
            <div className="mb-2 flex items-center gap-1.5 text-xs font-bold text-[#185ABD] dark:text-[#60A5FA]">
              <FileText className="h-3.5 w-3.5" />
              <span>Word — Документы (.docx)</span>
            </div>
            <div className="grid grid-cols-1 sm:grid-cols-3 gap-2.5">
              {WORD_TEMPLATE_PRESETS.map((tpl) => (
                <button
                  key={tpl.id}
                  type="button"
                  onClick={() => {
                    onApplyWordTemplate(tpl);
                    onClose();
                  }}
                  className="rounded-lg border border-[#CBD5E1] dark:border-[#334155] bg-[#F8FAFC] dark:bg-[#0F172A] p-3 text-left transition-colors hover:border-[#185ABD] hover:bg-[#EFF6FF] dark:hover:bg-[#1E3A8A]/30"
                >
                  <div className="text-xs font-bold text-[#1E2430] dark:text-[#F8FAFC]">{tpl.title}</div>
                  <div className="mt-1 text-[11px] text-[#475569] dark:text-[#94A3B8] leading-snug">{tpl.subtitle}</div>
                </button>
              ))}
            </div>
          </section>

          <section>
            <div className="mb-2 flex items-center gap-1.5 text-xs font-bold text-[#107C41] dark:text-[#34D399]">
              <FileSpreadsheet className="h-3.5 w-3.5" />
              <span>Excel — Таблицы с живыми формулами (.xlsx)</span>
            </div>
            <div className="grid grid-cols-1 sm:grid-cols-3 gap-2.5">
              {EXCEL_TEMPLATE_PRESETS.map((tpl) => (
                <button
                  key={tpl.id}
                  type="button"
                  onClick={() => {
                    onApplyExcelTemplate(tpl);
                    onClose();
                  }}
                  className="rounded-lg border border-[#CBD5E1] dark:border-[#334155] bg-[#F8FAFC] dark:bg-[#0F172A] p-3 text-left transition-colors hover:border-[#107C41] hover:bg-[#ECFDF5] dark:hover:bg-[#064E3B]/30"
                >
                  <div className="text-xs font-bold text-[#1E2430] dark:text-[#F8FAFC]">{tpl.title}</div>
                  <div className="mt-1 text-[11px] text-[#475569] dark:text-[#94A3B8] leading-snug">{tpl.subtitle}</div>
                </button>
              ))}
            </div>
          </section>

          <section>
            <div className="mb-2 flex items-center gap-1.5 text-xs font-bold text-[#C43E1C] dark:text-[#FB923C]">
              <Presentation className="h-3.5 w-3.5" />
              <span>PowerPoint — Презентации (.pptx)</span>
            </div>
            <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
              {SLIDES_TEMPLATE_PRESETS.map((tpl) => (
                <button
                  key={tpl.id}
                  type="button"
                  onClick={() => {
                    onApplySlidesTemplate(tpl);
                    onClose();
                  }}
                  className="rounded-lg border border-[#CBD5E1] dark:border-[#334155] bg-[#F8FAFC] dark:bg-[#0F172A] p-3 text-left transition-colors hover:border-[#C43E1C] hover:bg-[#FFF7ED] dark:hover:bg-[#7C2D12]/30"
                >
                  <div className="text-xs font-bold text-[#1E2430] dark:text-[#F8FAFC]">{tpl.title}</div>
                  <div className="mt-1 text-[11px] text-[#475569] dark:text-[#94A3B8] leading-snug">{tpl.subtitle}</div>
                </button>
              ))}
            </div>
          </section>
        </div>
      </div>
    </div>
  );
}
