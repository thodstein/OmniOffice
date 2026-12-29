import type { ArchitecturePreset, DonorCategory, GitHubDonor } from '../types/office';

export const DONOR_CATEGORIES: Array<{ id: DonorCategory | 'all'; label: string }> = [
  { id: 'all', label: 'Все модули' },
  { id: 'word', label: 'Текст (Word)' },
  { id: 'excel', label: 'Таблицы (Excel)' },
  { id: 'powerpoint', label: 'Презентации (PPT)' },
  { id: 'ooxml', label: 'OOXML / Конвертер' },
  { id: 'collab', label: 'Совместная работа и версии' },
  { id: 'shell', label: 'MS Ribbon и оболочка' },
  { id: 'pdf', label: 'PDF-модуль' },
];

export const GITHUB_DONORS: GitHubDonor[] = [
  {
    id: 'univer',
    name: 'Univer (Sheets / Docs / Slides)',
    repo: 'dream-num/univer',
    url: 'https://github.com/dream-num/univer',
    category: 'excel',
    categoryLabel: 'Таблицы (Excel)',
    license: 'Apache-2.0',
    starsApprox: '9.5k+',
    language: 'TypeScript',
    extractableParts: [
      'Canvas-движок рендера таблиц (60 FPS на 100k+ строк)',
      'Вычислительный движок Excel-формул и сводных таблиц',
      'Плагинная архитектура с единой шиной команд (CommandService)',
      'Условное форматирование, валидация ячеек и графики',
    ],
    strengths: [
      'Самый мощный современный open-source движок для Excel в браузере на TypeScript',
      'Модульный: можно вытащить только Sheets-движок и обернуть его в свой MS Office Ribbon',
      'Встроенная поддержка операций отката (Undo/Redo) и хуков для CRDT',
    ],
    caveats: [
      'Собственный формат снимков (IWorkbookData) требует слоя конвертации в .xlsx',
      'Дефолтный UI не похож 1-в-1 на MS Office — нужно заменить верхнюю ленту на Fluent Ribbon',
    ],
    roleInFrankenstein:
      'Основной движок электронных таблиц (Excel-вкладка) с формулами, фильтрами и рендером на Canvas.',
    integrationDifficulty: 'Средняя',
  },
  {
    id: 'superdoc',
    name: 'SuperDoc',
    repo: 'Harbour-Enterprises/superdoc',
    url: 'https://github.com/Harbour-Enterprises/superdoc',
    category: 'word',
    categoryLabel: 'Текст (Word)',
    license: 'AGPL-3.0',
    starsApprox: '1.8k+',
    language: 'TypeScript',
    extractableParts: [
      'Прямой парсер и рендер .docx без потери разметки Word',
      'Механизм рецензирования (Track Changes / исправления и комментарии)',
      'Нативное переключение режимов Редактирование / Рецензирование / Просмотр',
    ],
    strengths: [
      'Работает напрямую с файлами .docx в браузере — не нужен тяжёлый сервер рендеринга',
      'Построен поверх ProseMirror/Yjs, отлично стыкуется с совместным редактированием',
      'AGPL не является препятствием для личного использования в Омникоре',
    ],
    caveats: [
      'Очень сложные макросы VBA и экзотические фигуры Word могут рендериться упрощённо',
    ],
    roleInFrankenstein:
      'Движок текстовых документов (Word-вкладка) для нативной работы с .docx, комментариями и правками.',
    integrationDifficulty: 'Средняя',
  },
  {
    id: 'canvas-editor',
    name: 'Canvas-Editor',
    repo: 'Hufe921/canvas-editor',
    url: 'https://github.com/Hufe921/canvas-editor',
    category: 'word',
    categoryLabel: 'Текст (Word)',
    license: 'MIT',
    starsApprox: '5.5k+',
    language: 'TypeScript',
    extractableParts: [
      'Постраничная вёрстка A4 на HTML5 Canvas с реальными разрывами страниц',
      'Колонтитулы, водяные знаки, нумерация страниц, линейка и поля как в MS Word',
      'Формы, чекбоксы, таблицы внутри текста и экспорт в PDF',
    ],
    strengths: [
      'Визуально даёт 100% ощущение «листа Word», в отличие от обычных бесконечных веб-редакторов',
      'Лёгкий TypeScript-код, легко переписать тулбар под вкладки MS Word',
    ],
    caveats: [
      'Нет встроенного импорта сложных .docx — нужен мост конвертации (например, из ONLYOFFICE x2t или mammoth/docx)',
    ],
    roleInFrankenstein:
      'Альтернативный или дополнительный Word-рендерер для строгих печатных документов и шаблонов А4.',
    integrationDifficulty: 'Низкая',
  },
  {
    id: 'pptist',
    name: 'PPTist',
    repo: 'pipipi-pikachu/PPTist',
    url: 'https://github.com/pipipi-pikachu/PPTist',
    category: 'powerpoint',
    categoryLabel: 'Презентации (PPT)',
    license: 'AGPL-3.0',
    starsApprox: '7.2k+',
    language: 'TypeScript / Vue',
    extractableParts: [
      'Редактор слайдов с направляющими, слоями, фигурами, таблицами и диаграммами',
      'Импорт и экспорт .pptx (pptxgenjs + pptxtojson)',
      'Режим полноэкранного показа слайдов с указкой и заметками докладчика',
    ],
    strengths: [
      'Лучший на GitHub открытый аналог PowerPoint с готовым экспортом в .pptx',
      'Можно встроить изолированно как micro-frontend модуль во вкладку презентаций Омникора',
      'AGPL-лицензия не мешает свободно модифицировать и встраивать код в личный проект',
    ],
    caveats: [
      'Написан на Vue 3 — при React-ядре Омникора подключается через Web Component или iframe-мост с postMessage',
    ],
    roleInFrankenstein:
      'Модуль презентаций (PowerPoint-вкладка) с готовым редактором слайдов и экспортом в .pptx.',
    integrationDifficulty: 'Средняя',
  },
  {
    id: 'onlyoffice-core',
    name: 'ONLYOFFICE DocumentServer / core',
    repo: 'ONLYOFFICE/DocumentServer',
    url: 'https://github.com/ONLYOFFICE/DocumentServer',
    category: 'ooxml',
    categoryLabel: 'OOXML / Конвертер',
    license: 'AGPL-3.0',
    starsApprox: '5.8k+',
    language: 'C++ / JavaScript',
    extractableParts: [
      'Утилита x2t — лучший open-source C++ конвертер между DOCX/XLSX/PPTX/PDF/ODF',
      'Canvas-рендер всех трёх форматов (Word, Excel, PowerPoint) с 99% верностью MS Office',
      'Собственный SDK-движок макросов и шрифтового рендера',
    ],
    strengths: [
      'Эталонная точность отображения сложных документов Microsoft Office',
      'Для личного использования можно снять лимиты подключений и переделать скин под свой MS Ribbon',
      'Отдельно можно забрать только конвертер x2t в Docker-микросервис для Web-Франкенштейна',
    ],
    caveats: [
      'Тяжёлая кодовая база C++/JS и ресурсоёмкий Docker-контейнер при использовании всего сервера целиком',
    ],
    roleInFrankenstein:
      'Либо тяжёлое ядро-конвертер OOXML (x2t) на бэкенде, либо полноформатный fallback-движок для сложных файлов MS Office.',
    integrationDifficulty: 'Высокая',
  },
  {
    id: 'collabora-online',
    name: 'Collabora Online (LibreOfficeKit)',
    repo: 'CollaboraOnline/online',
    url: 'https://github.com/CollaboraOnline/online',
    category: 'ooxml',
    categoryLabel: 'OOXML / Конвертер',
    license: 'MPL-2.0',
    starsApprox: '2.5k+',
    language: 'C++ / TypeScript',
    extractableParts: [
      'WOPI-протокол интеграции с облачными дисками и системами версий',
      'Поддержка редких форматов (RTF, ODT, ODS, Visio, старые .doc/.xls)',
      'Готовый режим Tabbed UI (лента в стиле MS Office)',
    ],
    strengths: [
      'Открывает абсолютно любой офисный формат, существующий за последние 30 лет',
      'Чёткий протокол WOPI для подключения к Google Drive-шлюзу',
    ],
    caveats: [
      'Тайловый серверный рендер ощущается менее отзывчивым, чем клиентский Canvas (Univer/SuperDoc)',
    ],
    roleInFrankenstein:
      'Донор для WOPI-архитектуры и конвертации редких/устаревших форматов (.doc, .xls, .rtf, .odt).',
    integrationDifficulty: 'Высокая',
  },
  {
    id: 'hyperformula',
    name: 'HyperFormula',
    repo: 'handsontable/hyperformula',
    url: 'https://github.com/handsontable/hyperformula',
    category: 'excel',
    categoryLabel: 'Таблицы (Excel)',
    license: 'GPLv3',
    starsApprox: '2.3k+',
    language: 'TypeScript',
    extractableParts: [
      'Headless-вычислитель 386+ формул Excel (ВПР/VLOOKUP, СУММЕСЛИ, массивы)',
      'Граф зависимостей ячеек для мгновенного инкрементального пересчёта',
      'Вычисление табличных данных на сервере Омникора или в Web Worker',
    ],
    strengths: [
      'GPLv3 не ограничивает личный проект — получаете промышленный Excel-калькулятор бесплатно',
      'Можно использовать даже вне таблиц: например, для «живых» формул внутри текстовых документов Омникора!',
    ],
    caveats: [
      'Не имеет собственного UI — работает только как движок расчётов',
    ],
    roleInFrankenstein:
      'Сквозной вычислитель формул: для таблиц и «умных» расчётных вставок прямо внутри Word-документов.',
    integrationDifficulty: 'Низкая',
  },
  {
    id: 'fortune-sheet',
    name: 'FortuneSheet',
    repo: 'ruilisi/fortune-sheet',
    url: 'https://github.com/ruilisi/fortune-sheet',
    category: 'excel',
    categoryLabel: 'Таблицы (Excel)',
    license: 'MIT',
    starsApprox: '3.6k+',
    language: 'TypeScript / React',
    extractableParts: [
      'Компактная React-реализация таблиц (наследник Luckysheet без jQuery)',
      'Готовые диалоги фильтров, заморозки строк и базового форматирования',
    ],
    strengths: [
      'Очень простой старт в React-приложении и малый вес бандла по сравнению с Univer',
    ],
    caveats: [
      'Менее развитая экосистема плагинов и формул, чем у Univer',
    ],
    roleInFrankenstein:
      'Лёгкая альтернатива Univer, если нужна быстрая встройка таблиц в React за пару дней.',
    integrationDifficulty: 'Низкая',
  },
  {
    id: 'tiptap',
    name: 'TipTap + ProseMirror',
    repo: 'ueberdosis/tiptap',
    url: 'https://github.com/ueberdosis/tiptap',
    category: 'word',
    categoryLabel: 'Текст (Word)',
    license: 'MIT',
    starsApprox: '29k+',
    language: 'TypeScript',
    extractableParts: [
      'Расширяемые кастомные ноды (вставка карточек Омникора, задач, ссылок по @)',
      'Командное меню по / и горячие клавиши',
      'Идеальная связка с Yjs для совместного редактирования без конфликтов',
    ],
    strengths: [
      'Лучший фундамент для «фич поверх MS Office» — упоминаний, блоков Омникора и шаблонов',
    ],
    caveats: [
      'Из коробки не имеет постраничной вёрстки A4 — нужно комбинировать с SuperDoc или Canvas-Editor',
    ],
    roleInFrankenstein:
      'Слой умных расширений, слэш-команд и интеграции сущностей Омникора внутрь текстовых документов.',
    integrationDifficulty: 'Низкая',
  },
  {
    id: 'yjs-hocuspocus',
    name: 'Yjs + Hocuspocus',
    repo: 'yjs/yjs',
    url: 'https://github.com/yjs/yjs',
    category: 'collab',
    categoryLabel: 'Совместная работа и версии',
    license: 'MIT',
    starsApprox: '18k+',
    language: 'TypeScript',
    extractableParts: [
      'CRDT-структуры (Y.XmlFragment, Y.Map, Y.Array) для одновременного редактирования текста, ячеек и слайдов',
      'Awareness-протокол: цветные курсоры, выделения и присутствие пользователей в реальном времени',
      'y-indexeddb для мгновенной оффлайн-работы и автослияния после восстановления сети',
      'Hocuspocus Server (WebSocket + хуки автосохранения снапшотов в Google Диск)',
    ],
    strengths: [
      'Индустриальный стандарт совместного редактирования, нативно дружит с SuperDoc, TipTap и Univer',
      'Полностью решает конфликты при одновременном редактировании с разных устройств',
    ],
    caveats: [
      'Требует лёгкого Node.js WebSocket-сервера (Hocuspocus) или WebRTC-сигналинга для синхронизации между устройствами',
    ],
    roleInFrankenstein:
      'Единая шина одновременного редактирования, курсоров присутствия и оффлайн-кэша для всех модулей пакета.',
    integrationDifficulty: 'Средняя',
  },
  {
    id: 'loro-crdt',
    name: 'Loro CRDT',
    repo: 'loro-dev/loro',
    url: 'https://github.com/loro-dev/loro',
    category: 'collab',
    categoryLabel: 'Совместная работа и версии',
    license: 'MIT',
    starsApprox: '4.1k+',
    language: 'Rust / WASM / TS',
    extractableParts: [
      'Встроенный Time-Travel (мгновенный переход к любой точке истории версий без пересчёта)',
      'Поддержка иерархических деревьев (Tree CRDT) для структуры папок и слайдов',
      'Компактное бинарное хранение всей истории изменений',
    ],
    strengths: [
      'Идеален для глубокой локальной истории версий («машина времени» внутри документа)',
    ],
    caveats: [
      'Меньше готовых адаптеров для текстовых редакторов, чем у Yjs',
    ],
    roleInFrankenstein:
      'Движок гранулярной истории версий и Time-Travel откатов поверх Google Drive Revisions.',
    integrationDifficulty: 'Средняя',
  },
  {
    id: 'fluentui',
    name: 'Microsoft Fluent UI React v9',
    repo: 'microsoft/fluentui',
    url: 'https://github.com/microsoft/fluentui',
    category: 'shell',
    categoryLabel: 'MS Ribbon и оболочка',
    license: 'MIT',
    starsApprox: '19k+',
    language: 'TypeScript / React',
    extractableParts: [
      'Официальные токены, иконки и компоненты Microsoft 365 (Ribbon-кнопки, сплит-меню, панели, диалоги)',
      'Единая система доступности и горячих клавиш (Alt-подсказки KeyTips как в MS Office)',
      'Согласованные светлая и тёмная темы MS Office',
    ],
    strengths: [
      'Это буквально та библиотека, на которой Microsoft строит веб-версии Word, Excel и PowerPoint',
      'Позволяет обернуть разных доноров (Word/Excel/PPT) в один неразличимый интерфейс без «перескакивания»',
    ],
    caveats: [
      'Сам компонент Ribbon-ленты собирается из примитивов Fluent UI (TabList + Toolbar + Popover) по схеме MS Office',
    ],
    roleInFrankenstein:
      'Единый визуальный каркас MS Office Ribbon, панель быстрого доступа (QAT) и сквозные вкладки.',
    integrationDifficulty: 'Низкая',
  },
  {
    id: 'tauri-v2',
    name: 'Tauri v2',
    repo: 'tauri-apps/tauri',
    url: 'https://github.com/tauri-apps/tauri',
    category: 'shell',
    categoryLabel: 'MS Ribbon и оболочка',
    license: 'MIT / Apache-2.0',
    starsApprox: '89k+',
    language: 'Rust / TypeScript',
    extractableParts: [
      'Нативное десктоп-окно весом ~15 МБ вместо тяжёлого Electron',
      'Локальная файловая система + SQLite-кэш версий для оффлайн-работы',
      'Ассоциация системных файлов .docx/.xlsx/.pptx и системные горячие клавиши',
    ],
    strengths: [
      'Превращает веб-Франкенштейна в быстрый нативный MS Office на ПК с синхронизацией в Google Диск',
    ],
    caveats: [
      'Требуется только если Омникор запускается как десктопное приложение (для чистого веба не нужен)',
    ],
    roleInFrankenstein:
      'Опциональная нативная обёртка для мгновенного старта, локального кэша и оффлайн-версионирования.',
    integrationDifficulty: 'Средняя',
  },
  {
    id: 'pdfjs-stirling',
    name: 'PDF.js + Stirling-PDF',
    repo: 'Stirling-Tools/Stirling-PDF',
    url: 'https://github.com/Stirling-Tools/Stirling-PDF',
    category: 'pdf',
    categoryLabel: 'PDF-модуль',
    license: 'GPLv3 / Apache-2.0',
    starsApprox: '52k+',
    language: 'TypeScript / Java',
    extractableParts: [
      'Быстрый просмотр, поиск и аннотации PDF в браузере (PDF.js)',
      'Склейка, разбиение, OCR, подпись и конвертация PDF <-> Office (Stirling-PDF API)',
    ],
    strengths: [
      'Закрывает все PDF-сценарии внутри единой вкладки без сторонних программ',
    ],
    caveats: [
      'Stirling-PDF требует локального Docker-контейнера для тяжёлых операций OCR и конвертации',
    ],
    roleInFrankenstein:
      'Встроенный просмотрщик, редактор аннотаций и экспортёр PDF прямо внутри оболочки Омникора.',
    integrationDifficulty: 'Низкая',
  },
];

export const ARCHITECTURE_PRESETS: ArchitecturePreset[] = [
  {
    id: 'web-frankenstein',
    name: 'Вариант A: Web-Франкенштейн (Рекомендуемый)',
    subtitle: 'SuperDoc + Univer + PPTist + Fluent UI Ribbon + Yjs',
    summary:
      'Максимальный контроль над интерфейсом 1-в-1 как в MS Office, быстрый старт в браузере и глубокая встройка в Омникор без тяжёлых серверов рендера.',
    donorIds: ['fluentui', 'superdoc', 'univer', 'pptist', 'yjs-hocuspocus', 'pdfjs-stirling'],
    ooxmlFidelity: '85–92% (нативный .docx/.pptx + мост .xlsx)',
    bundleWeight: 'Лёгкий клиент + микро-WebSocket сервер',
    offlineSupport: 'Полный оффлайн через IndexedDB + Yjs',
    bestFor:
      'Личного веб-Омникора с единой лентой MS Office, быстрыми вкладками, кастомными фичами и синхронизацией с Google Диском.',
  },
  {
    id: 'ooxml-heavy',
    name: 'Вариант B: Максимальная точность OOXML',
    subtitle: 'ONLYOFFICE Core (x2t) + Fluent UI Shell + Yjs + Stirling-PDF',
    summary:
      'Берём рендер и конвертер x2t от ONLYOFFICE для 99% совместимости со сложными корпоративными файлами Microsoft, но накрываем их своей лентой MS Office и слоем Омникора.',
    donorIds: ['fluentui', 'onlyoffice-core', 'hyperformula', 'yjs-hocuspocus', 'pdfjs-stirling'],
    ooxmlFidelity: '98–99% (эталонная верность .docx/.xlsx/.pptx)',
    bundleWeight: 'Требуется Docker (2–4 ГБ ОЗУ) для ONLYOFFICE Core',
    offlineSupport: 'Частичный (нужен локальный Docker-инстанс)',
    bestFor:
      'Если в Омникоре часто открываются сложные сторонние документы со сложной вёрсткой, таблицами и макросами MS Office.',
  },
  {
    id: 'local-hybrid',
    name: 'Вариант C: Локально-облачный комбайн (Desktop + Web)',
    subtitle: 'Tauri v2 + Canvas-Editor + Univer + PPTist + Loro/Yjs',
    summary:
      'Единая кодовая база, работающая как нативное десктопное приложение (Tauri v2) и веб-модуль с мгновенным Time-Travel версионированием и фоновой синхронизацией в Google Диск.',
    donorIds: [
      'fluentui',
      'tauri-v2',
      'canvas-editor',
      'univer',
      'pptist',
      'yjs-hocuspocus',
      'loro-crdt',
    ],
    ooxmlFidelity: '85–90% + идеальная печатная вёрстка A4',
    bundleWeight: 'Нативный клиент ~15–25 МБ + локальный SQLite',
    offlineSupport: '100% Local-First с фоновым синком Google Drive',
    bestFor:
      'Максимальной скорости отклика, полной автономности без интернета и мгновенной машины времени по версиям.',
  },
];
