import { evaluateCellValue, type CellGrid } from './formulaEngine';
import type { ExcelSheetData, SlideDocumentItem } from './openXmlCodecs';

export interface OfficeDocumentTemplate {
  id: string;
  target: 'word' | 'excel' | 'powerpoint';
  name: string;
  description: string;
  title: string;
  wordText?: string;
  excelSheets?: ExcelSheetData[];
  slides?: SlideDocumentItem[];
}

/**
 * Resolves live Excel cell & formula tokens inside Word text:
 *  - {{Excel!C7}} -> evaluates C7 on active Excel sheet
 *  - {{=SUM(C2:C6)}} -> evaluates formula directly against active Excel sheet
 */
export function resolveLiveWordFormulas(text: string, excelGrid: CellGrid): string {
  return text.replace(/\{\{\s*(?:Excel!([A-Z]+\d+)|(=[^}]+))\s*\}\}/gi, (_match, cellRef, formula) => {
    if (cellRef) {
      const val = evaluateCellValue(String(cellRef).toUpperCase(), excelGrid);
      return val !== '' ? val : '0';
    }
    if (formula) {
      const virtualGrid: CellGrid = { ...excelGrid, ZZ999: String(formula).trim() };
      return evaluateCellValue('ZZ999', virtualGrid);
    }
    return _match;
  });
}

export const OFFICE_TEMPLATES: OfficeDocumentTemplate[] = [
  {
    id: 'tpl-word-tz',
    target: 'word',
    name: 'Техническое задание (ГОСТ / Омникор)',
    description: 'Структурированное ТЗ с живой формулой из таблицы Excel.',
    title: 'ТЗ_Модуль_Омникора.docx',
    wordText: `# Техническое задание модуля Омникора

## 1. Общие сведения
- Система: Омникор (OmniOffice)
- Платформы: Windows (Tauri v2) + Android (APK без GMS)
- Дата создания: ${new Date().toLocaleDateString('ru-RU')}

## 2. Расчёт трудоёмкости (живая связь с Excel)
- Итого дней по активной таблице: {{Excel!C7}}
- Среднее по этапам: {{=AVERAGE(C2:C6)}}

## 3. Требования к приёмке
- [ ] Полная оффлайн-работа и сохранение в OpenXML (.docx, .xlsx, .pptx)
- [ ] Отсутствие зависимости от Google-сервисов`,
  },
  {
    id: 'tpl-word-contract',
    target: 'word',
    name: 'Служебная записка / Протокол',
    description: 'Шаблон протокола решений с таблицей ответственных.',
    title: 'Протокол_Решений.docx',
    wordText: `# Протокол рабочего совещания Омникор

Дата: ${new Date().toLocaleDateString('ru-RU')}
Участники: Архитектор, Разработчик

## Принятые решения
1. Утвердить автономное хранение (Local-First) + WebDAV синхронизацию.
2. Зафиксировать оценку трудозатрат: {{Excel!C7}} дн.

| Задача | Срок | Статус |
| --- | --- | --- |
| Проверка Windows-сборки | Текущая неделя | В работе |
| Проверка Android APK | Текущая неделя | В работе |`,
  },
  {
    id: 'tpl-excel-estimate',
    target: 'excel',
    name: 'Смета и бюджет проекта',
    description: 'Таблица с формулами =SUM, =AVERAGE, =MAX и статусом.',
    title: 'Смета_Проекта.xlsx',
    excelSheets: [
      {
        id: 'sheet-estimate-1',
        name: 'Бюджет',
        grid: {
          A1: 'Статья расходов',
          B1: 'Категория',
          C1: 'Сумма',
          D1: 'Приоритет',
          E1: 'Примечание',
          A2: 'Сервер Nextcloud / WebDAV',
          B2: 'Инфраструктура',
          C2: '1200',
          D2: 'Высокий',
          E2: 'Собственный VPS без Google',
          A3: 'Домен и TLS-сертификат',
          B3: 'Инфраструктура',
          C3: '400',
          D3: 'Высокий',
          E3: 'Let’s Encrypt бесплатно',
          A4: 'Резервное хранилище S3/MinIO',
          B4: 'Бэкапы',
          C4: '800',
          D4: 'Средний',
          E4: 'Ежедневный снапшот',
          A5: 'Сборка и тестирование Android',
          B5: 'Устройства',
          C5: '600',
          D5: 'Средний',
          E5: 'Проверка без GMS',
          A6: 'Резерв на доработки',
          B6: 'Буфер',
          C6: '500',
          D6: 'Низкий',
          E6: '15% запас',
          A7: 'ИТОГО',
          B7: '=COUNT(C2:C6)',
          C7: '=SUM(C2:C6)',
          D7: '=AVERAGE(C2:C6)',
          E7: '=IF(C7>3000, "Проверить лимит", "В бюджете")',
        },
      },
    ],
  },
  {
    id: 'tpl-slides-pitch',
    target: 'powerpoint',
    name: 'Презентация релиза Омникора',
    description: '3 слайда с заметками докладчика для демонстрации.',
    title: 'Релиз_OmniOffice.pptx',
    slides: [
      {
        id: 'tpl-s1',
        title: 'Релиз OmniOffice 1.0 (Windows + Android)',
        subtitle: 'Гибридный офисный пакет внутри Омникора · 0% Google Services',
        body: '• Единая лента MS Office Ribbon (7 рабочих вкладок)\n• Полная оффлайн-автономность и открытые форматы OpenXML\n• Синхронизация по выбору: WebDAV / Syncthing / ZIP / Google Диск',
        notes: 'Открывающий слайд демонстрации готовой сборки.',
      },
      {
        id: 'tpl-s2',
        title: 'Ключевые возможности',
        subtitle: 'Word (.docx) · Excel (.xlsx) · PowerPoint (.pptx)',
        body: '• Живые формулы Excel прямо внутри Word ({{Excel!C7}})\n• Многолистовые таблицы и динамические SVG-диаграммы\n• Встроенные JS-макросы, рецензирование и Time-Travel Diff',
        notes: 'Показать переключение вкладок без смены окна.',
      },
      {
        id: 'tpl-s3',
        title: 'Готовность к работе',
        subtitle: 'Сборка Tauri v2 + PWA готова к установке',
        body: '• Windows: .msi / .exe (WebView2) или установка PWA\n• Android: .apk (minSdk 24, без GMS) или Touch PWA\n• Локальный экспорт полного пакета OmniOffice_Package.zip в 1 клик',
        notes: 'Завершение и переход к живому использованию.',
      },
    ],
  },
];
