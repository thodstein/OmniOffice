import type {
  ArchitecturePreset,
  DonorCategory,
  GitHubDonor,
  OmniCoreAnalysisResult,
  TzSection,
} from '../types/office';

export interface StackCoverageItem {
  key: string;
  label: string;
  shortLabel: string;
  covered: boolean;
  donors: string[];
}

export interface TzMetrics {
  sectionCount: number;
  wordCount: number;
  charCount: number;
  estimatedPages: number;
}

export function filterDonors(
  donors: GitHubDonor[],
  category: DonorCategory | 'all',
  query: string
): GitHubDonor[] {
  const normalized = query.trim().toLowerCase();
  return donors.filter((donor) => {
    const matchesCategory = category === 'all' || donor.category === category;
    if (!matchesCategory) return false;
    if (!normalized) return true;
    const haystack = [
      donor.name,
      donor.repo,
      donor.categoryLabel,
      donor.language,
      donor.roleInFrankenstein,
      ...donor.extractableParts,
    ]
      .join(' ')
      .toLowerCase();
    return haystack.includes(normalized);
  });
}

export function calculateStackCoverage(selectedDonors: GitHubDonor[]): StackCoverageItem[] {
  const buckets: Array<{
    key: string;
    label: string;
    shortLabel: string;
    categories: DonorCategory[];
  }> = [
    { key: 'word', label: 'Текстовый движок (Word)', shortLabel: 'Word / Текст', categories: ['word', 'ooxml'] },
    { key: 'excel', label: 'Табличный движок (Excel)', shortLabel: 'Excel / Таблицы', categories: ['excel', 'ooxml'] },
    { key: 'powerpoint', label: 'Презентации (PowerPoint)', shortLabel: 'PowerPoint', categories: ['powerpoint', 'ooxml'] },
    { key: 'collab', label: 'Совместная работа и версии', shortLabel: 'CRDT и версии', categories: ['collab'] },
    { key: 'shell', label: 'MS Office Ribbon оболочка', shortLabel: 'MS Ribbon', categories: ['shell'] },
    { key: 'pdf', label: 'PDF и конвертация', shortLabel: 'PDF / OOXML', categories: ['pdf', 'ooxml'] },
  ];

  return buckets.map((bucket) => {
    const matched = selectedDonors.filter((d) => bucket.categories.includes(d.category));
    return {
      key: bucket.key,
      label: bucket.label,
      shortLabel: bucket.shortLabel,
      covered: matched.length > 0,
      donors: matched.map((d) => d.name),
    };
  });
}

function formatDonorMatrixText(donors: GitHubDonor[]): string {
  if (donors.length === 0) {
    return 'Доноры пока не выбраны. Выберите один или несколько репозиториев во вкладке «Доноры GitHub».';
  }
  return donors
    .map((d, index) => {
      const parts = d.extractableParts.map((p) => `   - ${p}`).join('\n');
      return `${index + 1}. ${d.name} (${d.repo}) — [${d.categoryLabel}, ${d.language}, лицензия ${d.license} — ок для личного использования]
   Роль в «Франкенштейне»: ${d.roleInFrankenstein}
   Что забираем из кодовой базы:
${parts}`;
    })
    .join('\n\n');
}

export function buildDefaultTzSections(
  selectedDonors: GitHubDonor[],
  preset: ArchitecturePreset,
  analysis?: OmniCoreAnalysisResult | null
): TzSection[] {
  const donorNames = selectedDonors.map((d) => d.name).join(', ') || 'базовый набор доноров';
  const donorMatrix = formatDonorMatrixText(selectedDonors);

  const omnicoreContextBlock = analysis
    ? `\n\nРезультаты анализа файлов Омникора с Google Диска:\n${analysis.summary}\nОбнаруженный стек и модули: ${analysis.detectedStack.join(', ')}.\nРекомендуемый вектор интеграции: ${analysis.presetRationale}`
    : '\n\nПримечание: После подключения Google Диска и запуска анализа файлов вашего Омникора этот раздел автоматически дополнится конкретными модулями, путями и API вашего проекта.';

  const customFeaturesList =
    analysis && analysis.customFeaturesForOmniCore.length > 0
      ? analysis.customFeaturesForOmniCore.map((f, i) => `${i + 1}. ${f}`).join('\n')
      : [
          '1. Единая командная палитра (Ctrl+K) по всем действиям Ribbon, открытым вкладкам и файлам Омникора.',
          '2. Сквозные упоминания и живые вставки (@задача, @проект, @таблица) с привязкой к сущностям Омникора.',
          '3. Живые формулы HyperFormula/Univer внутри текстовых документов Word (пересчёт смет и отчётов на лету).',
          '4. Библиотека личных умных шаблонов (договоры, ТЗ, сметы) с автоподстановкой метаданных из Омникора.',
          '5. Режим «Split View» (два документа рядом в одном окне — например, Word-ТЗ слева и Excel-смета справа) без переключения окон.',
          '6. Локальные JS/TS-макросы вместо устаревшего VBA с прямым доступом к API Омникора и Google Диска.',
        ].join('\n');

  const integrationPointsText =
    analysis && analysis.integrationPoints.length > 0
      ? analysis.integrationPoints
          .map((pt, i) => `${i + 1}. ${pt.area} — ${pt.approach} (донор: ${pt.donorSource})`)
          .join('\n')
      : [
          '1. Единый shell-контейнер Омникора: офисный пакет подключается как внутренний модуль (Micro-Frontend / Workspace Tab), не открывая чужих вкладок браузера.',
          '2. Шина событий (OmniCore Event Bus): двунаправленный обмен событиями (document:opened, document:saved, entity:linked, command:executed).',
          '3. Единый слой авторизации: переиспользование Google OAuth токена Омникора для доступа к Google Drive API v3 без повторного логина.',
          '4. Сквозной поисковый индекс: индексация заголовков и полнотекстового содержимого локально кэшированных документов для мгновенного поиска внутри Омникора.',
        ].join('\n');

  const risksText =
    analysis && analysis.risks.length > 0
      ? analysis.risks.map((r, i) => `${i + 1}. Риск: ${r.risk}\n   Митигация: ${r.mitigation}`).join('\n')
      : [
          '1. Риск: Разные форматы внутреннего состояния у доноров (ProseMirror/SuperDoc, Univer Snapshot, PPTist JSON).\n   Митигация: Ввести единый адаптер OfficeDocumentAdapter с методами load(blob), save(): Blob, exportOOXML(), getCrdtState().',
          '2. Риск: Потеря сложного форматирования при двусторонней конвертации .xlsx/.docx.\n   Митигация: Хранить нативный CRDT-снимок рядом с OOXML-экспортом и при необходимости прогонять сложные файлы через микросервис ONLYOFFICE x2t.',
          '3. Риск: Конфликт горячих клавиш браузера (Ctrl+S, Ctrl+P, Ctrl+W) и MS Office.\n   Митигация: Перехват системных сочетаний в активном фокусе редактора (и/или запуск в Tauri/PWA-окне).',
        ].join('\n');

  const sections: TzSection[] = [
    {
      id: 'sec-1-overview',
      number: '1',
      title: 'Общие сведения, платформы (Windows + Android) и цели создания',
      summary: 'Назначение системы, целевые ОС (Windows и Android), папка OmniOffice на Google Диске и концепция «Франкенштейна».',
      tags: ['Windows', 'Android', 'Google Диск'],
      content: `1.1. Наименование подсистемы: Гибридный офисный пакет «OmniOffice» — встроенный модуль экосистемы Омникор.
1.2. Целевые платформы и единая кодовая база (БЕЗ зависимости от Google-сервисов):
- Windows 10/11: десктопная сборка через Tauri v2 (WebView2, .exe/.msi ~15 МБ) и/или локальная PWA с горячими клавишами (Ctrl+K, Ctrl+S, Split View) и прямым доступом к локальной папке OmniOffice.
- Android 10+ (включая AOSP / Huawei / устройства без Google Play Services): мобильная сборка из той же кодовой базы через Tauri v2 Mobile (APK) и/или автономная PWA с сенсорной лентой MS Office (>= 44px). Полное отсутствие привязки к GMS, Firebase SDK или Google Docs runtime.
1.3. Хранение и синхронизация файлов (Local-First + сменные адаптеры):
- Первичное хранилище: локальная файловая система устройства (папка OmniOffice + SQLite/IndexedDB для мгновенного оффлайна и версий).
- Синхронизация между Windows и Android без привязки к Google: Syncthing, WebDAV (Nextcloud / собственный сервер), S3/MinIO или экспорт/импорт ZIP-архива OmniOffice.
- Google Диск (папка OmniOffice): подключается исключительно как опциональный внешний коннектор (плагин) по желанию пользователя для чтения существующего ТЗ Омникора и выгрузки резервных копий — приложение полностью работоспособно и без него.
1.4. Правовой режим и подход к разработке: Приложение предназначено строго для личного использования. Разрешено свободное копирование, форкинг, извлечение отдельных подсистем и объединение кода из нескольких open-source репозиториев вне зависимости от типа их открытой лицензии (MIT, Apache-2.0, MPL-2.0, GPLv3, AGPL-3.0).
1.5. Выбранный архитектурный профиль: ${preset.name} (${preset.subtitle}).
Активный состав доноров: ${donorNames}.${omnicoreContextBlock}`,
    },
    {
      id: 'sec-2-donors',
      number: '2',
      title: 'Состав Open-Source доноров («Франкенштейн») и карта заимствований',
      summary: 'Конкретные GitHub-репозитории и какие именно модули из них извлекаются.',
      tags: ['GitHub', 'Доноры', 'Адаптеры'],
      content: `2.1. Принцип сборки: Вместо монолитного клона используется компонентный «Франкенштейн» — каждый тип документа обслуживается сильнейшим специализированным движком, но управляется единой Ribbon-панелью и единым слоем хранения/версионирования.

2.2. Матрица выбранных доноров и извлекаемых модулей:

${donorMatrix}

2.3. Контракт единого адаптера движков (IOfficeEngineAdapter):
Каждый подключённый движок-донор оборачивается в унифицированный TypeScript-интерфейс:
- mount(container, initialPayload, themeTokens) — монтирование холста без собственного верхнего тулбара донора;
- executeCommand(commandId, args) — выполнение команды с общей ленты MS Office (bold, insertTable, freezeRow, addSlide и т.д.);
- getSelectionState() — возврат активного состояния форматирования для подсветки кнопок на Ribbon;
- bindCrdtProvider(yDoc, awareness) — подключение к общей шине совместного редактирования;
- serializeToOOXML() / serializeSnapshot() — экспорт в .docx/.xlsx/.pptx и быстрый бинарный снимок для версий.`,
    },
    {
      id: 'sec-3-ui-ribbon',
      number: '3',
      title: 'Единый интерфейс в стиле MS Office (Fluent Ribbon без перескакивания)',
      summary: 'Структура вкладок, панель быстрого доступа, горячие клавиши и контекстные инструменты.',
      tags: ['MS Office', 'Ribbon', 'UX'],
      content: `3.1. Ключевое UX-требование: Пользователь не должен «перескакивать» между разными интерфейсами, стилями кнопок или окнами при переходе от текста к таблице или презентации. Положение базовых команд на ленте фиксировано по стандарту Microsoft Office 365 (Fluent Design).

3.2. Структура верхней оболочки:
- Панель быстрого доступа (Quick Access Toolbar): Сохранить в Google Диск, Автосохранение (Вкл/Выкл), Отменить (Ctrl+Z), Повторить (Ctrl+Y), История версий, Переключатель режима (Word / Excel / PowerPoint / Омникор).
- Постоянный ряд вкладок Ribbon:
  1) «Файл» (Backstage-меню): Создать из шаблона, Открыть с Google Диска, Сохранить копию, Экспорт (DOCX / XLSX / PPTX / PDF / Markdown), Сведения и права доступа, История версий.
  2) «Главная»: Буфер обмена, Шрифт (гарнитура, кегль, начертание, цвет), Абзац/Выравнивание, Стили (Word) / Числовые форматы (Excel) / Макет слайда (PowerPoint), Поиск и замена.
  3) «Вставка»: Таблица, Изображение, Диаграмма, Ссылка, Комментарий, Сноска/Колонтитул, Блок Омникора (ссылка на задачу/проект/файл).
  4) «Макет / Разметка»: Поля, Ориентация, Размер листа A4, Колонки, Область печати / Темы слайдов.
  5) «Формулы / Данные» (контекстная вкладка для Excel-режима): Мастер функций, Сортировка, Фильтр, Сводная таблица, Проверка данных.
  6) «Рецензирование»: Правописание, Примечания, Режим исправлений (Track Changes), Сравнить версии.
  7) «Вид»: Режим чтения, Разметка страницы, Сетка, Линейка, Панель навигации по заголовкам, Разделить экран (Split View), Масштаб (50%–200%).
  8) «Омникор»: Синхронизация с Google Диском, AI-анализ документа, Макросы/Скрипты, Связи в графе знаний.

3.3. Навигация и многодокументность:
- Вкладки открытых документов (MDI Tab Bar) внутри единого окна: можно держать открытыми одновременно .docx, .xlsx и .pptx, переключаясь по Ctrl+Tab.
- Поддержка Alt-подсказок (KeyTips) и классических сочетаний MS Office (Ctrl+B/I/U, Ctrl+K, Ctrl+H, Ctrl+S, F2 для редактирования ячейки).`,
    },
    {
      id: 'sec-4-google-drive',
      number: '4',
      title: 'Независимое хранение файлов (Local-First) и опциональная синхронизация',
      summary: 'Абстракция IStorageAdapter: локальная папка OmniOffice на Windows/Android, WebDAV/Syncthing/S3 и опциональный плагин Google Диска.',
      tags: ['No-Google', 'Local-First', 'WebDAV / Диск'],
      content: `4.1. Принцип нулевой зависимости от Google-сервисов:
Ядро OmniOffice (Windows + Android) не использует Google Play Services (GMS), не требует аккаунта Google для запуска и хранит все файлы локально в открытых форматах (.docx, .xlsx, .pptx, .csv, .md, .json) в папке «OmniOffice».

4.2. Сменные адаптеры хранилища (интерфейс IStorageAdapter):
- LocalFSAdapter (по умолчанию для Windows и Android): работа напрямую с папкой OmniOffice на диске / во внутренней памяти + кэш IndexedDB/SQLite.
- SyncAdapter (Syncthing / WebDAV / Nextcloud / S3-MinIO): автоматическая P2P- или self-hosted синхронизация папки OmniOffice между Windows-ПК и Android без участия сторонних корпораций.
- OptionalGoogleDriveAdapter (подключаемый плагин): используется только по желанию пользователя для импорта существующих файлов Омникора с Google Диска, просмотра Drive Revisions и выгрузки папки OmniOffice в облако.

4.3. Операции управления файлами и безопасность:
- Навигация по дереву папок, поиск по имени и типу файла (DOCX, XLSX, PPTX, Markdown, CSV, PDF), локальный экспорт всей папки «OmniOffice.zip».
- Любая мутирующая или деструктивная операция во внешнем облаке (создание/перезапись файлов в папке OmniOffice на Google Диске, удаление, откат версии) обязана запрашивать явное подтверждение пользователя через диалоговое окно.
- Оптимистичное локальное сохранение каждые 2–3 секунды гарантирует отсутствие потерь данных при полном отсутствии интернета.`,
    },
    {
      id: 'sec-5-collab',
      number: '5',
      title: 'Одновременное редактирование в реальном времени (CRDT)',
      summary: 'Синхронизация нескольких сессий/устройств, курсоры присутствия и бесконфликтное слияние.',
      tags: ['CRDT', 'Yjs', 'Real-time'],
      content: `5.1. Архитектура одновременного редактирования:
Для бесшовной работы с нескольких устройств (ПК + ноутбук + планшет) или совместной работы с приглашёнными участниками используется CRDT-слой на базе Yjs + Hocuspocus (WebSocket) с резервным оффлайн-кэшем y-indexeddb.

5.2. Модель данных по типам документов:
- Текстовые документы (Word): Y.XmlFragment (привязан к SuperDoc/ProseMirror), комментарии и исправления в Y.Map('comments').
- Электронные таблицы (Excel): иерархия Y.Map('sheets') -> Y.Map('cells') с атомарным обновлением формулы/значения/стиля конкретной ячейки, чтобы редактирование A1 не блокировало B2.
- Презентации (PowerPoint): Y.Array('slides') + Y.Map элементов каждого слайда (координаты, текст, Z-index).

5.3. Механики присутствия и разрешения конфликтов:
- Отображение живых курсоров, выделений диапазонов и имени активного участника (Awareness API) с задержкой < 120 мс.
- Автоматическое слияние оффлайн-правок при возвращении в сеть (детерминированное слияние CRDT без ручных конфликтов).
- Мягкая блокировка (Soft Lock) при одновременном редактировании одной и той же ячейки таблицы или экспорте бинарного файла в Google Диск.`,
    },
    {
      id: 'sec-6-versions',
      number: '6',
      title: 'Система сохранения и управления историей версий',
      summary: 'Двухуровневое версионирование: локальные CRDT-снапшоты + облачные ревизии Google Drive.',
      tags: ['Версии', 'Diff', 'Откат'],
      content: `6.1. Двухуровневая модель истории версий:
Уровень 1 — Облачные ревизии (Google Drive Revisions API):
- При каждом явном сохранении (Ctrl+S), закрытии сессии или создании именованной вехи в Google Диск отправляется обновлённый файл, автоматически формируя ревизию в Google Drive.
- Панель «История версий» запрашивает GET /drive/v3/files/{fileId}/revisions и отображает список версий: номер, дату и время, автора, размер файла и флаг «Хранить навсегда» (keepForever).

Уровень 2 — Детальные CRDT-снапшоты (Time-Travel):
- Каждые 5 минут активного редактирования или перед крупными операциями сохраняется компактный бинарный вектор состояния Yjs/Loro (в локальном IndexedDB/SQLite или скрытом файле метаданных .omnioffice.history рядом на Диске).
- Позволяет проматывать историю изменений с точностью до отдельных правок абзацев и ячеек.

6.2. Функции работы с версиями:
- Именованные версии (например, «Согласовано v1.0», «Перед рефакторингом таблицы»).
- Визуальное сравнение версий (Side-by-side или Inline Diff для текста, подсветка изменённых ячеек и формул для таблиц).
- Безопасный откат: восстановление выбранной версии всегда создаёт новую верхнюю ревизию (не уничтожая промежуточную историю) и требует явного подтверждения пользователя.
- Восстановление копией («Сохранить эту версию как новый файл в Google Диске»).`,
    },
    {
      id: 'sec-7-extra-features',
      number: '7',
      title: 'Дополнительные фичи поверх стандартного MS Office',
      summary: 'Функции, ради которых имеет смысл собирать собственный «Франкенштейн» внутри Омникора.',
      tags: ['Суперсилы', 'Омникор', 'Автоматизация'],
      content: `7.1. Возможности, отсутствующие или ограниченные в классическом MS Office, но встроенные в OmniOffice:

${customFeaturesList}

7.2. Интеграция AI-помощника по запросу:
- Контекстная генерация и проверка таблиц, саммари длинных документов и актуализация разделов ТЗ без копирования текста в сторонние окна.
- Автоматическое формирование списка изменений (Changelog) между двумя ревизиями документа перед сохранением версии на Google Диск.`,
    },
    {
      id: 'sec-8-omnicore-architecture',
      number: '8',
      title: 'Архитектура интеграции с Омникором',
      summary: 'Точки стыковки модулей, шина событий, маршрутизация и единый индекс.',
      tags: ['Архитектура', 'API', 'Модули'],
      content: `8.1. Точки интеграции офисного пакета в Омникор:

${integrationPointsText}

8.2. Изоляция доноров разных фреймворков:
- React/TypeScript-доноры (Fluent UI, Univer, SuperDoc, TipTap) монтируются напрямую в дерево приложения Омникора.
- Vue-донор (PPTist) собирается как автономный Web Component / изолированный iframe-контейнер и общается с главной лентой MS Office по строго типизированному каналу OmniBridgeMessage (RPC через postMessage).
- Опциональные серверные конвертеры (ONLYOFFICE x2t, Stirling-PDF, Hocuspocus) запускаются в едином docker-compose стеке и проксируются через единый API Gateway Омникора.`,
    },
    {
      id: 'sec-9-nfr',
      number: '9',
      title: 'Нефункциональные требования (производительность, оффлайн, безопасность)',
      summary: 'Целевые метрики отклика, лимиты объёма документов и защита данных.',
      tags: ['SLA', 'Оффлайн', 'Безопасность'],
      content: `9.1. Производительность:
- Холодное открытие документа до 50 страниц или таблицы до 50 000 ячеек: <= 1.5 сек.
- Переключение между вкладками открытых документов (Word <-> Excel <-> PowerPoint): <= 120 мс (сохранение состояния в памяти).
- Задержка ввода текста / редактирования ячейки: <= 16 мс (60 FPS).
- Время отображения чужого курсора в совместном режиме: <= 150 мс в пределах одного региона.

9.2. Надёжность и оффлайн:
- Полная сохранность несохранённых правок при внезапном закрытии вкладки или обрыве сети (локальный журнал операций IndexedDB).
- Автоматическое восстановление WebSocket-соединения с экспоненциальной задержкой и досинхронизацией CRDT.

9.3. Безопасность личного контура:
- Токены доступа Google Drive хранятся только в памяти клиента (запрещена запись access_token в localStorage).
- Ключи AI API и секреты серверных сервисов хранятся исключительно на сервере в переменных окружения.
- Все операции удаления и перезаписи файлов Google Диска защищены явным подтверждением пользователя.`,
    },
    {
      id: 'sec-10-roadmap',
      number: '10',
      title: 'Дорожная карта реализации, риски и критерии приёмки',
      summary: 'Поэтапный план сборки «Франкенштейна», реестр рисков и чек-лист готовности.',
      tags: ['Roadmap', 'Риски', 'Приёмка'],
      content: `10.1. Этапы реализации:
- Этап 1 (MVP — 2–3 недели): Единая оболочка MS Office Fluent Ribbon, авторизация Google Диска, проводник файлов Омникора, подключение Word-донора (SuperDoc/Canvas-Editor) и Excel-донора (Univer), сохранение и чтение версий Drive Revisions.
- Этап 2 (v1.0 — 3–4 недели): Встройка PowerPoint-донора (PPTist) через Bridge, запуск Hocuspocus + Yjs для одновременного редактирования и оффлайн-кэша, визуальный Diff версий, Split View.
- Этап 3 (v2.0 — 2–3 недели): Конвертер сложных файлов (x2t / Stirling-PDF), сквозные @-ссылки на сущности Омникора, единая командная палитра Ctrl+K, система JS-макросов и опциональная сборка Tauri v2.

10.2. Ключевые технические риски и способы митигации:

${risksText}

10.3. Критерии приёмки:
- Пользователь открывает .docx, .xlsx и .pptx с Google Диска внутри Омникора без перескакивания в другие окна и программы.
- Верхняя лента вкладок сохраняет единое расположение и стилистику MS Office при переключении типов файлов.
- Одновременное редактирование одного документа в двух окнах/устройствах синхронизируется без потери символов и ячеек.
- История версий показывает реальные ревизии Google Диска и позволяет безопасно откатить документ с подтверждением.`,
    },
  ];

  if (analysis?.tailoredSectionAddendum) {
    sections.push({
      id: 'sec-11-omnicore-tailored',
      number: '11',
      title: 'Специфика интеграции по результатам анализа вашего Омникора',
      summary: 'Персональный раздел, сформированный на основе реальных файлов Омникора с Google Диска.',
      tags: ['Анализ Омникора', 'Google Диск'],
      content: analysis.tailoredSectionAddendum,
    });
  }

  return sections;
}

export function countTzMetrics(sections: TzSection[]): TzMetrics {
  const combinedText = sections
    .map((s) => `${s.title} ${s.content}`)
    .join(' ')
    .trim();
  const words = combinedText ? combinedText.split(/\s+/).filter(Boolean).length : 0;
  const chars = combinedText.length;
  const estimatedPages = Math.max(1, Math.ceil(words / 320));
  return {
    sectionCount: sections.length,
    wordCount: words,
    charCount: chars,
    estimatedPages,
  };
}

export function compileTzToMarkdown(
  sections: TzSection[],
  meta: {
    projectName: string;
    presetName: string;
    donorNames: string[];
    generatedAt: string;
  }
): string {
  const header = [
    `# Техническое задание: ${meta.projectName}`,
    '',
    `- **Дата редакции:** ${meta.generatedAt}`,
    `- **Архитектурный профиль:** ${meta.presetName}`,
    `- **Состав open-source доноров:** ${meta.donorNames.join(', ') || 'не выбран'}`,
    `- **Режим использования:** Личное приложение (ограничения open-source лицензий не применяются)`,
    '',
    '---',
    '',
  ].join('\n');

  const body = sections
    .map((sec) => `## ${sec.number}. ${sec.title}\n\n${sec.content.trim()}`)
    .join('\n\n---\n\n');

  return `${header}${body}\n`;
}

function escapeHtml(input: string): string {
  return input
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

export function compileTzToHtml(
  sections: TzSection[],
  meta: {
    projectName: string;
    presetName: string;
    donorNames: string[];
    generatedAt: string;
  }
): string {
  const bodyHtml = sections
    .map((sec) => {
      const paragraphs = sec.content
        .split('\n\n')
        .map((block) => `<p>${escapeHtml(block).replace(/\n/g, '<br/>')}</p>`)
        .join('\n');
      return `<section><h2>${escapeHtml(sec.number)}. ${escapeHtml(sec.title)}</h2>\n${paragraphs}</section>`;
    })
    .join('\n<hr/>\n');

  return `<!doctype html>
<html lang="ru">
<head>
<meta charset="utf-8" />
<title>ТЗ — ${escapeHtml(meta.projectName)}</title>
<style>
  body { font-family: 'Segoe UI', Arial, sans-serif; color: #1E2430; max-width: 820px; margin: 32px auto; line-height: 1.6; padding: 0 24px; }
  h1 { color: #185ABD; border-bottom: 2px solid #185ABD; padding-bottom: 10px; }
  h2 { color: #1E2430; margin-top: 28px; }
  .meta { background: #F8FAFC; border: 1px solid #E2E5EC; padding: 14px 18px; border-radius: 6px; font-size: 14px; }
  hr { border: 0; border-top: 1px solid #E2E5EC; margin: 24px 0; }
</style>
</head>
<body>
  <h1>Техническое задание: ${escapeHtml(meta.projectName)}</h1>
  <div class="meta">
    <div><strong>Дата редакции:</strong> ${escapeHtml(meta.generatedAt)}</div>
    <div><strong>Архитектурный профиль:</strong> ${escapeHtml(meta.presetName)}</div>
    <div><strong>Open-source доноры:</strong> ${escapeHtml(meta.donorNames.join(', ') || 'не выбраны')}</div>
  </div>
  ${bodyHtml}
</body>
</html>`;
}

export function formatFileSize(bytesStr?: string): string {
  if (!bytesStr) return '—';
  const bytes = Number(bytesStr);
  if (!Number.isFinite(bytes) || bytes < 0) return '—';
  if (bytes < 1024) return `${bytes} Б`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} КБ`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} МБ`;
}

export function getMimeFriendlyLabel(mimeType: string): string {
  switch (mimeType) {
    case 'application/vnd.google-apps.folder':
      return 'Папка';
    case 'application/vnd.google-apps.document':
      return 'Google Документ';
    case 'application/vnd.google-apps.spreadsheet':
      return 'Google Таблица';
    case 'application/vnd.google-apps.presentation':
      return 'Google Презентация';
    case 'application/vnd.openxmlformats-officedocument.wordprocessingml.document':
      return 'Word (.docx)';
    case 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet':
      return 'Excel (.xlsx)';
    case 'application/vnd.openxmlformats-officedocument.presentationml.presentation':
      return 'PowerPoint (.pptx)';
    case 'application/pdf':
      return 'PDF';
    case 'text/markdown':
      return 'Markdown';
    case 'text/plain':
      return 'Текст';
    default:
      return mimeType.split('/').pop() || 'Файл';
  }
}
