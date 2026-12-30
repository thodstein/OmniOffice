/**
 * OmniOffice Voice Engine & 20 Voice Features
 * 
 * Includes:
 * 1. Catalog and metadata for 20 distinctive voice features across Word, Excel, Slides, and Suite Navigation.
 * 2. Natural language parsing with Russian and English regex patterns, cell coordinate resolvers, and Excel formula generators.
 * 3. Text formatting engine for continuous voice dictation with spoken punctuation conversion.
 * 4. Web Audio API procedural sound synthesizer (chimes for listening, success, error) with zero assets.
 * 5. Web Speech Synthesis (TTS) reader with Russian voice preference and playback controls.
 * 6. Browser SpeechRecognition lifecycle wrapper with interim results and simulated offline test runner.
 */

import { numberToRussianWords } from './proOfficeFeatures';

export type VoiceModule = 'word' | 'excel' | 'powerpoint' | 'files' | 'any';
export type VoiceCategory = 'navigation' | 'word' | 'excel' | 'slides' | 'tts_ai';

export interface VoiceFeatureDef {
  id: string; // 'v1' .. 'v20'
  num: number; // 1 .. 20
  title: string;
  category: VoiceCategory;
  categoryLabel: string;
  commandPattern: string;
  aliases: string[];
  description: string;
  demoPhrase: string;
  targetModule: VoiceModule;
}

export const VOICE_FEATURES: VoiceFeatureDef[] = [
  // --- Навигация и интерфейс (4 фичи) ---
  {
    id: 'v1',
    num: 1,
    title: 'Переключение модулей офиса',
    category: 'navigation',
    categoryLabel: 'Навигация и окно',
    commandPattern: '«Переключи на [Word | Excel | Слайды | Файлы]»',
    aliases: ['открой ворд', 'переключи на эксель', 'открой слайды', 'покажи файлы', 'перейти в презентацию'],
    description: 'Мгновенное переключение активного рабочего пространства без использования мыши.',
    demoPhrase: 'переключи на эксель',
    targetModule: 'any',
  },
  {
    id: 'v2',
    num: 2,
    title: 'Голосовое переключение темы оформления',
    category: 'navigation',
    categoryLabel: 'Навигация и окно',
    commandPattern: '«[Тёмная | Светлая] тема»',
    aliases: ['включи темную тему', 'ночной режим', 'светлая тема', 'дневной режим', 'переключи тему'],
    description: 'Активация темного или светлого режима интерфейса для комфортной работы при разном освещении.',
    demoPhrase: 'тёмная тема',
    targetModule: 'any',
  },
  {
    id: 'v3',
    num: 3,
    title: 'Полноэкранный режим и показ презентации',
    category: 'navigation',
    categoryLabel: 'Навигация и окно',
    commandPattern: '«Полноэкранный режим» / «Показ слайдов»',
    aliases: ['полный экран', 'запусти презентацию', 'показ слайдов', 'слайд шоу', 'выйди из показа'],
    description: 'Запуск презентации на весь экран (F5) или переключение полноэкранного режима браузера.',
    demoPhrase: 'показ слайдов',
    targetModule: 'any',
  },
  {
    id: 'v4',
    num: 4,
    title: 'Голосовой вызов панелей и Pro-инструментов',
    category: 'navigation',
    categoryLabel: 'Навигация и окно',
    commandPattern: '«Открой [поиск | палитру | копилот | pro инструменты]»',
    aliases: ['открой поиск', 'палитра команд', 'открой ии копилот', 'открой про инструменты', 'закрой окна'],
    description: 'Открытие командной палитры (Ctrl+K), боковой панели ИИ или центра 20 Pro-инструментов.',
    demoPhrase: 'открой про инструменты',
    targetModule: 'any',
  },

  // --- Текстовый процессор Word (6 фич) ---
  {
    id: 'v5',
    num: 5,
    title: 'Непрерывная диктовка с авто-пунктуацией',
    category: 'word',
    categoryLabel: 'Текстовый процессор Word',
    commandPattern: '«Диктуй: [текст с точками и запятыми]»',
    aliases: ['диктовка', 'пиши текст', 'запиши в документ', 'новый абзац'],
    description: 'Трансформация голоса в форматированный текст с автоматической заменой знаков препинания («точка», «запятая», «новый абзац»).',
    demoPhrase: 'диктуй: Привет запятая это тестовый протокол собрания точка новый абзац Повестка утверждена точка',
    targetModule: 'word',
  },
  {
    id: 'v6',
    num: 6,
    title: 'Озвучивание документа вслух (Text-to-Speech)',
    category: 'word',
    categoryLabel: 'Текстовый процессор Word',
    commandPattern: '«Прочитай документ вслух» / «Останови чтение»',
    aliases: ['прочитай документ', 'озвучь текст', 'читай вслух', 'стоп чтение', 'останови чтение'],
    description: 'Синтез речи через SpeechSynthesis для проверки благозвучия текста и вычитки опечаток на слух.',
    demoPhrase: 'прочитай документ вслух',
    targetModule: 'word',
  },
  {
    id: 'v7',
    num: 7,
    title: 'Голосовое форматирование текста',
    category: 'word',
    categoryLabel: 'Текстовый процессор Word',
    commandPattern: '«Сделай [жирным | курсивом | заголовок 1 | заголовок 2]»',
    aliases: ['жирный текст', 'курсив', 'заголовок один', 'заголовок два', 'сбрось форматирование'],
    description: 'Применение стилей форматирования к выделенному тексту или добавление структурированных заголовков.',
    demoPhrase: 'сделай жирным',
    targetModule: 'word',
  },
  {
    id: 'v8',
    num: 8,
    title: 'Голосовая вставка таблиц и списков',
    category: 'word',
    categoryLabel: 'Текстовый процессор Word',
    commandPattern: '«Вставь таблицу [3 на 3]» / «Вставь список»',
    aliases: ['вставь таблицу', 'таблица 3 на 3', 'маркированный список', 'нумерованный список', 'вставь цитату'],
    description: 'Автоматическая генерация разметки таблиц, маркированных и нумерованных списков в месте курсора.',
    demoPhrase: 'вставь таблицу 3 на 3',
    targetModule: 'word',
  },
  {
    id: 'v9',
    num: 9,
    title: 'Голосовая вставка счёта и водяного знака',
    category: 'word',
    categoryLabel: 'Текстовый процессор Word',
    commandPattern: '«Вставь счёт на оплату» / «Водяной знак [текст]»',
    aliases: ['вставь счет', 'вставь счет на оплату', 'добавь водяной знак', 'вставь оглавление'],
    description: 'Мгновенная вставка официального бухгалтерского счёта с НДС и суммой прописью или грифа конфиденциальности.',
    demoPhrase: 'вставь счёт на оплату',
    targetModule: 'word',
  },
  {
    id: 'v10',
    num: 10,
    title: 'Голосовое выделение, очистка и буфер',
    category: 'word',
    categoryLabel: 'Текстовый процессор Word',
    commandPattern: '«Выдели всё» / «Очисти документ» / «Отмени»',
    aliases: ['выдели все', 'очисти документ', 'отмени действие', 'скопируй все'],
    description: 'Команды быстрого редактирования документа, отката изменений и работы с буфером обмена.',
    demoPhrase: 'выдели всё',
    targetModule: 'word',
  },

  // --- Электронные таблицы Excel (6 фич) ---
  {
    id: 'v11',
    num: 11,
    title: 'Голосовая навигация по ячейкам',
    category: 'excel',
    categoryLabel: 'Электронные таблицы Excel',
    commandPattern: '«Перейди в ячейку [B4 | A1 | C10]» / «Вниз / Вверх»',
    aliases: ['ячейка b4', 'перейди в а1', 'ячейка с10', 'шаг вниз', 'шаг вправо'],
    description: 'Перемещение фокуса по координатам сетки без кликов мыши (поддерживает русские и латинские буквы).',
    demoPhrase: 'перейди в ячейку B4',
    targetModule: 'excel',
  },
  {
    id: 'v12',
    num: 12,
    title: 'Голосовой ввод данных и чисел в ячейку',
    category: 'excel',
    categoryLabel: 'Электронные таблицы Excel',
    commandPattern: '«Запиши [число или текст] в ячейку»',
    aliases: ['запиши 15000', 'введи 42', 'запиши выручка за январь', 'поставь 100'],
    description: 'Ввод числовых или строковых данных прямо в активную ячейку таблицы.',
    demoPhrase: 'запиши 15000 в ячейку',
    targetModule: 'excel',
  },
  {
    id: 'v13',
    num: 13,
    title: 'Голосовой расчет формул (Сумма, Среднее, Итог)',
    category: 'excel',
    categoryLabel: 'Электронные таблицы Excel',
    commandPattern: '«Посчитай сумму [диапазона B1:B10 | столбца B]»',
    aliases: ['посчитай сумму', 'сумма столбца b', 'посчитай среднее', 'максимум диапазона', 'итог'],
    description: 'Автоматическая генерация математических формул (=SUM, =AVERAGE, =MAX) по голосу.',
    demoPhrase: 'посчитай сумму диапазона B1:B10',
    targetModule: 'excel',
  },
  {
    id: 'v14',
    num: 14,
    title: 'Голосовое управление листами книги',
    category: 'excel',
    categoryLabel: 'Электронные таблицы Excel',
    commandPattern: '«Создай лист [Название]» / «Переключи на лист [...]»',
    aliases: ['создай лист продажи', 'новый лист бюджет', 'переключи на лист сводка', 'удали лист'],
    description: 'Добавление новых рабочих листов в книгу или переключение между существующими.',
    demoPhrase: 'создай лист Продажи',
    targetModule: 'excel',
  },
  {
    id: 'v15',
    num: 15,
    title: 'Голосовое построение диаграмм Excel',
    category: 'excel',
    categoryLabel: 'Электронные таблицы Excel',
    commandPattern: '«Построй [столбчатую | круговую | линейную] диаграмму»',
    aliases: ['построй диаграмму', 'круговая диаграмма', 'столбчатый график', 'линейный график', 'покажи график'],
    description: 'Автоматическое открытие аналитической панели и визуализация данных текущей таблицы.',
    demoPhrase: 'построй столбчатую диаграмму',
    targetModule: 'excel',
  },
  {
    id: 'v16',
    num: 16,
    title: 'Озвучивание значений ячеек и итогов',
    category: 'excel',
    categoryLabel: 'Электронные таблицы Excel',
    commandPattern: '«Озвучь значение ячейки» / «Прочитай итог»',
    aliases: ['озвучь ячейку', 'прочитай значение', 'сколько в ячейке', 'озвучь итог'],
    description: 'Синтезатор речи проговаривает вычисленное значение активной ячейки словами на русском языке.',
    demoPhrase: 'озвучь значение ячейки',
    targetModule: 'excel',
  },

  // --- Презентации PowerPoint / OmniSlides (4 фичи) ---
  {
    id: 'v17',
    num: 17,
    title: 'Голосовой спикер-кликер (Перелистывание слайдов)',
    category: 'slides',
    categoryLabel: 'Презентации PowerPoint',
    commandPattern: '«Следующий слайд» / «Предыдущий» / «На слайд [номер]»',
    aliases: ['следующий слайд', 'вперед', 'предыдущий слайд', 'назад', 'перейди на слайд 2', 'первый слайд'],
    description: 'Управление докладом на сцене без физического кликера: голосовые команды перехода по слайдам.',
    demoPhrase: 'следующий слайд',
    targetModule: 'powerpoint',
  },
  {
    id: 'v18',
    num: 18,
    title: 'Голосовое добавление слайдов с макетом',
    category: 'slides',
    categoryLabel: 'Презентации PowerPoint',
    commandPattern: '«Добавь слайд [Титульный | Тезисы | 2 колонки | KPI | Матрица]»',
    aliases: ['добавь слайд тезисы', 'добавь слайд две колонки', 'добавь слайд кпи', 'добавь слайд матрица', 'новый слайд'],
    description: 'Создание слайда с выбранным бизнес-шаблоном разметки одной короткой фразой.',
    demoPhrase: 'добавь слайд 2 колонки',
    targetModule: 'powerpoint',
  },
  {
    id: 'v19',
    num: 19,
    title: 'Голосовая смена темы презентации',
    category: 'slides',
    categoryLabel: 'Презентации PowerPoint',
    commandPattern: '«Смени тему на [Изумруд | Сапфир | Тёмная студия | Неон]»',
    aliases: ['тема сапфир', 'тема изумруд', 'смени тему на темная студия', 'тема кримсон', 'тема чертеж'],
    description: 'Мгновенное изменение цветовой палитры, шрифтов и фона всей колоды слайдов.',
    demoPhrase: 'смени тему на изумруд',
    targetModule: 'powerpoint',
  },
  {
    id: 'v20',
    num: 20,
    title: 'Голосовой суфлёр заметок спикера',
    category: 'slides',
    categoryLabel: 'Презентации PowerPoint',
    commandPattern: '«Прочитай заметки докладчика» / «Суфлёр»',
    aliases: ['прочитай заметки', 'озвучь заметки докладчика', 'суфлер', 'подсказка спикеру'],
    description: 'Озвучивание скрытых заметок к текущему слайду в наушники спикера перед аудиторией.',
    demoPhrase: 'прочитай заметки докладчика',
    targetModule: 'powerpoint',
  },
];

export interface VoiceAppContext {
  activeModule: 'word' | 'excel' | 'powerpoint' | 'files';
  isDarkMode: boolean;
  wordText?: string;
  excelActiveCell?: string;
  excelActiveCellValue?: string | number;
  slidesCount?: number;
  activeSlideIndex?: number;
  activeSlideNotes?: string;
}

export type ParsedVoiceAction =
  | { type: 'switch_module'; module: 'word' | 'excel' | 'powerpoint' | 'files' }
  | { type: 'switch_theme'; theme: 'dark' | 'light' | 'toggle' }
  | { type: 'toggle_fullscreen'; enter?: boolean }
  | { type: 'open_modal'; modal: 'pro' | 'palette' | 'ai' | 'voice' | 'templates' | 'library' | 'audit' }
  | { type: 'toggle_focus'; enter?: boolean }
  | { type: 'close_modals' }
  | { type: 'word_dictate'; text: string; formattedHtml: string }
  | { type: 'speak_text'; text: string; source: 'word' | 'excel_cell' | 'slides_notes' | 'custom' }
  | { type: 'stop_speaking' }
  | { type: 'word_format'; format: 'bold' | 'italic' | 'underline' | 'h1' | 'h2' | 'bulletList' | 'orderedList' | 'blockquote' | 'clear' }
  | { type: 'word_insert_table'; rows: number; cols: number }
  | { type: 'word_insert_template'; template: 'invoice' | 'toc' | 'watermark'; arg?: string }
  | { type: 'word_command'; action: 'select_all' | 'clear' | 'undo' | 'copy' }
  | { type: 'excel_select_cell'; cell: string }
  | { type: 'excel_set_cell_value'; value: string; cell?: string }
  | { type: 'excel_insert_formula'; formula: string; explanation: string }
  | { type: 'excel_sheet_action'; action: 'create' | 'select' | 'delete'; sheetName: string }
  | { type: 'excel_show_chart'; chartType: 'bar' | 'pie' | 'line' }
  | { type: 'slides_navigate'; direction: 'next' | 'prev' | 'first' | 'last' | 'jump'; slideIndex?: number }
  | { type: 'slides_add'; layout: 'title' | 'bullets' | 'two-column' | 'kpi' | 'matrix' | 'table'; title?: string }
  | { type: 'slides_theme'; themeId: string; themeName: string }
  | { type: 'ai_prompt'; prompt: string };

export interface VoiceParseResult {
  featureId?: string;
  matchedFeature?: VoiceFeatureDef;
  confidence: number;
  action: ParsedVoiceAction;
  feedbackText: string;
  rawPhrase?: string;
}

/**
 * Transforms spoken Russian punctuation tokens into standard typographical characters
 * and handles capitalization.
 */
export function formatDictatedPunctuation(rawText: string): string {
  if (!rawText) return '';
  let text = rawText.trim();

  // Replace punctuation phrases using Unicode character properties so Cyrillic boundaries work
  const replacements: Array<[RegExp, string]> = [
    [/(?:^|(?<=[\s\p{P}]))(?:новый абзац|с новой строки)(?=$|[\s\p{P}])/giu, '\n\n'],
    [/(?:^|(?<=[\s\p{P}]))восклицательный знак(?=$|[\s\p{P}])/giu, '!'],
    [/(?:^|(?<=[\s\p{P}]))вопросительный знак(?=$|[\s\p{P}])/giu, '?'],
    [/(?:^|(?<=[\s\p{P}]))точка с запятой(?=$|[\s\p{P}])/giu, ';'],
    [/(?:^|(?<=[\s\p{P}]))двоеточие(?=$|[\s\p{P}])/giu, ':'],
    [/(?:^|(?<=[\s\p{P}]))запятая(?=$|[\s\p{P}])/giu, ','],
    [/(?:^|(?<=[\s\p{P}]))точка(?=$|[\s\p{P}])/giu, '.'],
    [/(?:^|(?<=[\s\p{P}]))(?:тире|дефис)(?=$|[\s\p{P}])/giu, ' — '],
    [/(?:^|(?<=[\s\p{P}]))(?:открыть скобку|открывающая скобка)(?=$|[\s\p{P}])/giu, ' ('],
    [/(?:^|(?<=[\s\p{P}]))(?:закрыть скобку|закрывающая скобка)(?=$|[\s\p{P}])/giu, ') '],
    [/(?:^|(?<=[\s\p{P}]))открыть кавычки(?=$|[\s\p{P}])/giu, ' «'],
    [/(?:^|(?<=[\s\p{P}]))закрыть кавычки(?=$|[\s\p{P}])/giu, '» '],
  ];

  for (const [pattern, rep] of replacements) {
    text = text.replace(pattern, rep);
  }

  // Normalize spaces before punctuation
  text = text
    .replace(/\s+([.,!?:;»\)])/g, '$1')
    .replace(/([«\(])\s+/g, '$1')
    .replace(/[ \t]+/g, ' ');

  // Capitalize start of sentences
  const paragraphs = text.split('\n\n');
  const capitalizedParas = paragraphs.map((p) => {
    let trimmed = p.trim();
    if (!trimmed) return '';
    // Capitalize first alphabetical character in paragraph even when leading with punctuation/brackets
    trimmed = trimmed.replace(/^([\s([«'"`]*)([a-zа-яё])/iu, (_, prefix, char) => prefix + char.toUpperCase());
    // Capitalize after . ! ?
    trimmed = trimmed.replace(/([.!?]\s+[([«'"`]*)([a-zа-яё])/giu, (_, p1, p2) => p1 + p2.toUpperCase());
    return trimmed;
  });

  return capitalizedParas.join('\n\n');
}

/**
 * Converts formatted plain text paragraphs into clean HTML paragraphs for Word.
 */
export function dictatedTextToHtml(text: string): string {
  if (!text) return '';
  const paras = text.split(/\n\n+/);
  return paras
    .map((p) => {
      const clean = p.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').trim();
      return clean ? `<p>${clean}</p>` : '';
    })
    .filter(Boolean)
    .join('');
}

/**
 * Maps Russian spoken letter names to Latin column names (e.g., 'А' -> 'A', 'Б' -> 'B', 'Ц' -> 'C').
 */
export const RU_TO_EN_COLUMNS: Record<string, string> = {
  а: 'A',
  a: 'A',
  б: 'B',
  b: 'B',
  в: 'B',
  с: 'C',
  c: 'C',
  ц: 'C',
  д: 'D',
  d: 'D',
  е: 'E',
  e: 'E',
  ф: 'F',
  f: 'F',
  г: 'G',
  g: 'G',
  х: 'H',
  h: 'H',
  и: 'I',
  i: 'I',
  дж: 'J',
  j: 'J',
  к: 'K',
  k: 'K',
  л: 'L',
  l: 'L',
  м: 'M',
  m: 'M',
  н: 'N',
  n: 'N',
  о: 'O',
  o: 'O',
  п: 'P',
  p: 'P',
};

/**
 * Parses a spoken coordinate like "B4", "Б 4", "ячейка C 10", "А один".
 */
export function parseExcelCellReference(spoken: string): string | null {
  if (!spoken) return null;
  const s = spoken.toLowerCase().trim();

  // Pattern 1: standard Latin or Cyrillic letter + digits (e.g. "b4", "б4", "a12", "с5")
  const m = s.match(/(?:ячейк[а-я]*\s*)?([a-zа-я]{1,2})\s*[- ]?(\d{1,5})/i);
  if (m) {
    const rawCol = m[1].toLowerCase();
    const row = m[2];
    let col = '';
    for (const char of rawCol) {
      col += RU_TO_EN_COLUMNS[char] || char.toUpperCase();
    }
    if (/^[A-Z]+$/.test(col) && Number(row) >= 1) {
      return `${col}${row}`;
    }
  }

  // Words for 1..9
  const wordDigits: Record<string, number> = {
    один: 1,
    два: 2,
    три: 3,
    четыре: 4,
    пять: 5,
    шесть: 6,
    семь: 7,
    восемь: 8,
    девять: 9,
    десять: 10,
  };
  const wordMatch = s.match(/(?:ячейк[а-я]*\s*)?([a-zа-я])\s+(один|два|три|четыре|пять|шесть|семь|восемь|девять|десять)/i);
  if (wordMatch) {
    const rawCol = wordMatch[1].toLowerCase();
    const col = RU_TO_EN_COLUMNS[rawCol] || rawCol.toUpperCase();
    const row = wordDigits[wordMatch[2].toLowerCase()];
    if (col && row) {
      return `${col}${row}`;
    }
  }

  return null;
}

/**
 * Builds an Excel formula from a voice phrase.
 */
export function buildExcelFormulaFromVoice(
  spoken: string,
  activeCell: string = 'B11'
): { formula: string; explanation: string } | null {
  const s = spoken.toLowerCase().trim();

  // 1. Explicit range sum: "сумма диапазона b1:b10" or "посчитай сумму b1:b10"
  const rangeSum = s.match(/(?:посчитай |вставь )?сумм[уа]\s+(?:диапазона )?([a-zа-я]\d+)\s*(?:до|:|по)\s*([a-zа-я]\d+)/i);
  if (rangeSum) {
    const c1 = parseExcelCellReference(rangeSum[1]) || rangeSum[1].toUpperCase();
    const c2 = parseExcelCellReference(rangeSum[2]) || rangeSum[2].toUpperCase();
    return {
      formula: `=SUM(${c1}:${c2})`,
      explanation: `Формула суммы диапазона ${c1}:${c2}`,
    };
  }

  // 2. Column sum: "сумма столбца b"
  const colSum = s.match(/(?:посчитай |вставь )?сумм[уа]\s+столбца\s+([a-zа-я])/i);
  if (colSum) {
    const rawCol = colSum[1].toLowerCase();
    const col = RU_TO_EN_COLUMNS[rawCol] || rawCol.toUpperCase();
    return {
      formula: `=SUM(${col}1:${col}20)`,
      explanation: `Формула суммы первых 20 строк столбца ${col}`,
    };
  }

  // 3. Average range: "среднее b1:b10"
  const rangeAvg = s.match(/(?:посчитай |вставь )?среднее (?:диапазона )?([a-zа-я]\d+)\s*(?:до|:|по)\s*([a-zа-я]\d+)/i);
  if (rangeAvg) {
    const c1 = parseExcelCellReference(rangeAvg[1]) || rangeAvg[1].toUpperCase();
    const c2 = parseExcelCellReference(rangeAvg[2]) || rangeAvg[2].toUpperCase();
    return {
      formula: `=AVERAGE(${c1}:${c2})`,
      explanation: `Формула среднего значения ${c1}:${c2}`,
    };
  }

  // 4. Default sum above active cell
  if (/посчитай сумму|вставь сумму|посчитай итог|автосумма/i.test(s)) {
    const match = activeCell.match(/^([A-Z]+)(\d+)$/);
    if (match) {
      const col = match[1];
      const row = parseInt(match[2], 10);
      const startRow = Math.max(1, row - 10);
      const endRow = Math.max(1, row - 1);
      return {
        formula: `=SUM(${col}${startRow}:${col}${endRow})`,
        explanation: `Формула автосуммы диапазона ${col}${startRow}:${col}${endRow}`,
      };
    }
    return {
      formula: '=SUM(B2:B10)',
      explanation: 'Формула суммы диапазона B2:B10',
    };
  }

  // 5. Max / Min
  if (/максимум/i.test(s)) {
    return { formula: '=MAX(B2:B20)', explanation: 'Формула максимального значения диапазона' };
  }
  if (/минимум/i.test(s)) {
    return { formula: '=MIN(B2:B20)', explanation: 'Формула минимального значения диапазона' };
  }

  return null;
}

/**
 * Main Voice Parser: Maps a transcribed voice phrase into one of the 20 features
 * or AI document instructions.
 */
export function parseVoiceCommand(
  rawTranscript: string,
  context: VoiceAppContext = { activeModule: 'word', isDarkMode: false }
): VoiceParseResult {
  const transcript = (rawTranscript || '').trim();
  const parsed = parseVoiceCommandCore(transcript, context);
  return { ...parsed, rawPhrase: transcript };
}

function parseVoiceCommandCore(
  transcript: string,
  context: VoiceAppContext
): VoiceParseResult {
  const lower = transcript.toLowerCase();

  // --- AI intent prefix ("ИИ: ...", "AI: ...", "Компьютер: ...") ---
  const aiPrefixMatch = transcript.match(/^(?:ии|ai|ассистент|компьютер|бот)[\s,:]+(.+)$/i);
  if (aiPrefixMatch) {
    const prompt = aiPrefixMatch[1].trim();
    return {
      confidence: 0.98,
      action: { type: 'ai_prompt', prompt },
      feedbackText: `Передаю команду ИИ: «${prompt}»`,
    };
  }

  // --- 1. FEATURE 1: Переключение модулей ---
  if (/(?:переключи(?:сь|ть)?\s+на|открой|покажи)\s+(?:ворд|word|документ)/i.test(lower)) {
    return {
      featureId: 'v1',
      matchedFeature: VOICE_FEATURES[0],
      confidence: 0.95,
      action: { type: 'switch_module', module: 'word' },
      feedbackText: 'Переключаю на текстовый процессор Word',
    };
  }
  if (/(?:переключи(?:сь|ть)?\s+на|открой|покажи)\s+(?:эксель|excel|таблиц[уы])/i.test(lower)) {
    return {
      featureId: 'v1',
      matchedFeature: VOICE_FEATURES[0],
      confidence: 0.95,
      action: { type: 'switch_module', module: 'excel' },
      feedbackText: 'Переключаю на электронные таблицы Excel',
    };
  }
  if (/(?:переключи(?:сь|ть)?\s+на|открой|покажи)\s+(?:слайд[ы]?|slides|презентаци[юи]|powerpoint)/i.test(lower)) {
    return {
      featureId: 'v1',
      matchedFeature: VOICE_FEATURES[0],
      confidence: 0.95,
      action: { type: 'switch_module', module: 'powerpoint' },
      feedbackText: 'Переключаю на презентации PowerPoint',
    };
  }
  if (/(?:переключи(?:сь|ть)?\s+на|открой|покажи)\s+(?:файл[ы]?|диск|омникор|хранилище)/i.test(lower)) {
    return {
      featureId: 'v1',
      matchedFeature: VOICE_FEATURES[0],
      confidence: 0.95,
      action: { type: 'switch_module', module: 'files' },
      feedbackText: 'Открываю хранилище файлов',
    };
  }

  // --- Slides theme check before generic theme (Feature 19) ---
  if (/(?:тема|смени тему на)\s+(?:изумруд|emerald)/i.test(lower)) {
    return {
      featureId: 'v19',
      matchedFeature: VOICE_FEATURES[18],
      confidence: 0.96,
      action: { type: 'slides_theme', themeId: 'emerald', themeName: 'Изумруд (ESG)' },
      feedbackText: 'Тема презентации изменена на «Изумруд»',
    };
  }
  if (/(?:тема|смени тему на)\s+(?:сапфир|синий|деловой)/i.test(lower)) {
    return {
      featureId: 'v19',
      matchedFeature: VOICE_FEATURES[18],
      confidence: 0.96,
      action: { type: 'slides_theme', themeId: 'executive', themeName: 'Деловой Сапфир' },
      feedbackText: 'Тема презентации изменена на «Деловой Сапфир»',
    };
  }
  if (/(?:тема|смени тему на)\s+(?:т[ёе]мн(?:ая|ую)\s+студи[юя]|midnight)/i.test(lower)) {
    return {
      featureId: 'v19',
      matchedFeature: VOICE_FEATURES[18],
      confidence: 0.96,
      action: { type: 'slides_theme', themeId: 'midnight', themeName: 'Тёмная Студия' },
      feedbackText: 'Тема презентации изменена на «Тёмная Студия»',
    };
  }
  if (/(?:тема|смени тему на)\s+(?:кримсон|рубин|бордовый)/i.test(lower)) {
    return {
      featureId: 'v19',
      matchedFeature: VOICE_FEATURES[18],
      confidence: 0.96,
      action: { type: 'slides_theme', themeId: 'crimson', themeName: 'Кримсон Бордо' },
      feedbackText: 'Тема презентации изменена на «Кримсон Бордо»',
    };
  }
  if (/(?:тема|смени тему на)\s+(?:бумага|paper|минимализм)/i.test(lower)) {
    return {
      featureId: 'v19',
      matchedFeature: VOICE_FEATURES[18],
      confidence: 0.96,
      action: { type: 'slides_theme', themeId: 'paper', themeName: 'Чистая Бумага' },
      feedbackText: 'Тема презентации изменена на «Чистая Бумага»',
    };
  }
  if (/(?:тема|смени тему на)\s+(?:черт[ёе]ж|инженерная|blueprint)/i.test(lower)) {
    return {
      featureId: 'v19',
      matchedFeature: VOICE_FEATURES[18],
      confidence: 0.96,
      action: { type: 'slides_theme', themeId: 'blueprint', themeName: 'Инженерный Чертёж' },
      feedbackText: 'Тема презентации изменена на «Инженерный Чертёж»',
    };
  }

  // --- 2. FEATURE 2: Переключение темы интерфейса (тёмная / светлая) ---
  if (/(?:включи\s+)?т[ёе]мн(?:ая|ый|ую)\s+(?:тем[аеу]|режим)|ночн(?:ой|ая|ый|ую)\s+(?:режим|тема|тем[уе])/i.test(lower)) {
    return {
      featureId: 'v2',
      matchedFeature: VOICE_FEATURES[1],
      confidence: 0.96,
      action: { type: 'switch_theme', theme: 'dark' },
      feedbackText: 'Включена тёмная тема интерфейса',
    };
  }
  if (/(?:включи\s+)?светл(?:ая|ый|ую)\s+(?:тем[аеу]|режим)|дневн(?:ой|ая|ый|ую)\s+(?:режим|тема|тем[уе])/i.test(lower)) {
    return {
      featureId: 'v2',
      matchedFeature: VOICE_FEATURES[1],
      confidence: 0.96,
      action: { type: 'switch_theme', theme: 'light' },
      feedbackText: 'Включена светлая тема интерфейса',
    };
  }
  if (/(?:смени тему на|тема)\s+(?:т[ёе]мную|светлую)|^(?:смени тему|переключи тему)$/i.test(lower)) {
    return {
      featureId: 'v2',
      matchedFeature: VOICE_FEATURES[1],
      confidence: 0.9,
      action: { type: 'switch_theme', theme: 'toggle' },
      feedbackText: 'Переключаю тему оформления',
    };
  }

  // --- 3. FEATURE 3: Полноэкранный режим / Показ слайдов ---
  if (/показ слайдов|запусти презентаци[юи]|слайд[ -]?шоу/i.test(lower)) {
    return {
      featureId: 'v3',
      matchedFeature: VOICE_FEATURES[2],
      confidence: 0.95,
      action: { type: 'toggle_fullscreen', enter: true },
      feedbackText: 'Запускаю режим показа слайдов',
    };
  }
  if (/выйти из показа|останови показ|закрой показ/i.test(lower)) {
    return {
      featureId: 'v3',
      matchedFeature: VOICE_FEATURES[2],
      confidence: 0.95,
      action: { type: 'toggle_fullscreen', enter: false },
      feedbackText: 'Выход из режима показа',
    };
  }
  if (/полн(?:ый|оэкранный)\s+экран/i.test(lower)) {
    return {
      featureId: 'v3',
      matchedFeature: VOICE_FEATURES[2],
      confidence: 0.92,
      action: { type: 'toggle_fullscreen' },
      feedbackText: 'Переключаю полноэкранный режим',
    };
  }

  // --- 4. FEATURE 4: Вызов панелей (Ctrl+K, Pro, AI, Templates) ---
  if (/(?:открой|покажи)\s+(?:поиск|палитр[уе]|быстрый поиск|ctrl\s*k)/i.test(lower)) {
    return {
      featureId: 'v4',
      matchedFeature: VOICE_FEATURES[3],
      confidence: 0.95,
      action: { type: 'open_modal', modal: 'palette' },
      feedbackText: 'Открываю командную палитру (Ctrl+K)',
    };
  }
  if (/(?:открой|покажи)\s+(?:про|pro|про[- ]инструменты|инструмент[ы]?)/i.test(lower)) {
    return {
      featureId: 'v4',
      matchedFeature: VOICE_FEATURES[3],
      confidence: 0.95,
      action: { type: 'open_modal', modal: 'pro' },
      feedbackText: 'Открываю центр 20 Pro-инструментов',
    };
  }
  if (/(?:открой|покажи)\s+(?:ии|копилот|ассистент|ai copilot)/i.test(lower)) {
    return {
      featureId: 'v4',
      matchedFeature: VOICE_FEATURES[3],
      confidence: 0.95,
      action: { type: 'open_modal', modal: 'ai' },
      feedbackText: 'Открываю боковую панель ИИ Copilot',
    };
  }
  if (/(?:открой|покажи)\s+(?:шаблон[ы]?|галере[юе]\s+шаблонов)/i.test(lower)) {
    return {
      featureId: 'v4',
      matchedFeature: VOICE_FEATURES[3],
      confidence: 0.95,
      action: { type: 'open_modal', modal: 'templates' },
      feedbackText: 'Открываю галерею готовых шаблонов',
    };
  }
  if (/режим фокуса|дзен[- ]?режим|фокус[- ]?режим/i.test(lower)) {
    return {
      featureId: 'v3',
      matchedFeature: VOICE_FEATURES[2],
      confidence: 0.94,
      action: { type: 'toggle_focus' },
      feedbackText: 'Переключаю режим фокусировки (Zen Mode)',
    };
  }
  if (/(?:открой|покажи)\s+(?:мои документы|библиотек[уе]|список документов)/i.test(lower)) {
    return {
      featureId: 'v4',
      matchedFeature: VOICE_FEATURES[3],
      confidence: 0.95,
      action: { type: 'open_modal', modal: 'library' },
      feedbackText: 'Открываю библиотеку сохранённых документов',
    };
  }
  if (/(?:(?:открой|запусти|покажи)\s+)?(?:проверк[уа]\s+пакета|аудит\s+(?:пакета|документов)|инспектор(?:\s+качества)?)/i.test(lower)) {
    return {
      featureId: 'v4',
      matchedFeature: VOICE_FEATURES[3],
      confidence: 0.95,
      action: { type: 'open_modal', modal: 'audit' },
      feedbackText: 'Запускаю единую проверку качества пакета (Word / Excel / Slides)',
    };
  }
  if (/закрой (?:все )?окн[ао]|отмена|закрыть/i.test(lower)) {
    return {
      featureId: 'v4',
      matchedFeature: VOICE_FEATURES[3],
      confidence: 0.9,
      action: { type: 'close_modals' },
      feedbackText: 'Закрываю открытые окна',
    };
  }

  // --- 5. FEATURE 5: Диктовка в Word ---
  const dictateMatch = transcript.match(/^(?:диктуй|диктовка|запиши текст|вставь текст|пиши)[\s,:]+(.+)$/i);
  if (dictateMatch) {
    const raw = dictateMatch[1].trim();
    const formatted = formatDictatedPunctuation(raw);
    const html = dictatedTextToHtml(formatted);
    return {
      featureId: 'v5',
      matchedFeature: VOICE_FEATURES[4],
      confidence: 0.96,
      action: { type: 'word_dictate', text: formatted, formattedHtml: html },
      feedbackText: `Надиктовано в документ: «${formatted.slice(0, 50)}${formatted.length > 50 ? '…' : ''}»`,
    };
  }

  // --- 6. FEATURE 6: Чтение документа вслух (TTS) ---
  if (/стоп чтение|останови чтение|хватит читать|замолчи/i.test(lower)) {
    return {
      featureId: 'v6',
      matchedFeature: VOICE_FEATURES[5],
      confidence: 0.97,
      action: { type: 'stop_speaking' },
      feedbackText: 'Останавливаю чтение вслух',
    };
  }
  if (/прочитай (?:документ|текст|вслух)|озвучь (?:документ|текст)|читай вслух/i.test(lower)) {
    const rawWord = context.wordText || 'В документе пока нет текста для прочтения.';
    return {
      featureId: 'v6',
      matchedFeature: VOICE_FEATURES[5],
      confidence: 0.94,
      action: { type: 'speak_text', text: rawWord, source: 'word' },
      feedbackText: 'Читаю текст документа вслух',
    };
  }

  // --- 7. FEATURE 7: Форматирование текста (Word) ---
  if (/сделай (?:жирн(?:ым)?|полужирн(?:ым)?)|жирный текст/i.test(lower)) {
    return {
      featureId: 'v7',
      matchedFeature: VOICE_FEATURES[6],
      confidence: 0.94,
      action: { type: 'word_format', format: 'bold' },
      feedbackText: 'Применяю полужирное начертание',
    };
  }
  if (/сделай курсив(?:ом)?|курсив/i.test(lower)) {
    return {
      featureId: 'v7',
      matchedFeature: VOICE_FEATURES[6],
      confidence: 0.94,
      action: { type: 'word_format', format: 'italic' },
      feedbackText: 'Применяю курсив',
    };
  }
  if (/заголовок (?:один|1)|заголовок первого уровня/i.test(lower)) {
    return {
      featureId: 'v7',
      matchedFeature: VOICE_FEATURES[6],
      confidence: 0.95,
      action: { type: 'word_format', format: 'h1' },
      feedbackText: 'Применяю стиль Заголовок 1',
    };
  }
  if (/заголовок (?:два|2)|заголовок второго уровня/i.test(lower)) {
    return {
      featureId: 'v7',
      matchedFeature: VOICE_FEATURES[6],
      confidence: 0.95,
      action: { type: 'word_format', format: 'h2' },
      feedbackText: 'Применяю стиль Заголовок 2',
    };
  }
  if (/сбрось форматирование|обычный текст/i.test(lower)) {
    return {
      featureId: 'v7',
      matchedFeature: VOICE_FEATURES[6],
      confidence: 0.9,
      action: { type: 'word_format', format: 'clear' },
      feedbackText: 'Очищаю форматирование текста',
    };
  }

  // --- 8. FEATURE 8: Вставка таблиц и списков (Word) ---
  const tableMatch = lower.match(/вставь таблиц[уе](?:\s*(\d+)\s*(?:на|x|х)\s*(\d+))?/i);
  if (tableMatch) {
    const rows = tableMatch[1] ? parseInt(tableMatch[1], 10) : 3;
    const cols = tableMatch[2] ? parseInt(tableMatch[2], 10) : 3;
    return {
      featureId: 'v8',
      matchedFeature: VOICE_FEATURES[7],
      confidence: 0.95,
      action: { type: 'word_insert_table', rows, cols },
      feedbackText: `Вставляю таблицу ${rows}×${cols} в документ`,
    };
  }
  if (/(?:вставь|сделай)?\s*нумерованный список/i.test(lower)) {
    return {
      featureId: 'v8',
      matchedFeature: VOICE_FEATURES[7],
      confidence: 0.94,
      action: { type: 'word_format', format: 'orderedList' },
      feedbackText: 'Вставляю нумерованный список в Word',
    };
  }
  if (/(?:вставь|сделай)?\s*(?:маркированный\s+)?список/i.test(lower)) {
    return {
      featureId: 'v8',
      matchedFeature: VOICE_FEATURES[7],
      confidence: 0.93,
      action: { type: 'word_format', format: 'bulletList' },
      feedbackText: 'Вставляю маркированный список в Word',
    };
  }
  if (/(?:вставь|сделай)\s+цитат[уы]/i.test(lower)) {
    return {
      featureId: 'v8',
      matchedFeature: VOICE_FEATURES[7],
      confidence: 0.93,
      action: { type: 'word_format', format: 'blockquote' },
      feedbackText: 'Оформляю блок как цитату в Word',
    };
  }

  // --- 9. FEATURE 9: Вставка счёта и водяного знака ---
  if (/вставь сч[её]т(?: на оплату)?|сформируй счет/i.test(lower)) {
    return {
      featureId: 'v9',
      matchedFeature: VOICE_FEATURES[8],
      confidence: 0.95,
      action: { type: 'word_insert_template', template: 'invoice' },
      feedbackText: 'Вставляю официальный бухгалтерский счёт с НДС и суммой прописью',
    };
  }
  if (/вставь оглавлени[ея]|авто[- ]?toc/i.test(lower)) {
    return {
      featureId: 'v9',
      matchedFeature: VOICE_FEATURES[8],
      confidence: 0.94,
      action: { type: 'word_insert_template', template: 'toc' },
      feedbackText: 'Вставляю авто-оглавление документа',
    };
  }
  const watermarkMatch = lower.match(/(?:вставь|добавь) водян(?:ой|ого) знак[а]?\s+(.+)$/i);
  if (watermarkMatch) {
    const wmText = watermarkMatch[1].trim().toUpperCase();
    return {
      featureId: 'v9',
      matchedFeature: VOICE_FEATURES[8],
      confidence: 0.95,
      action: { type: 'word_insert_template', template: 'watermark', arg: wmText },
      feedbackText: `Устанавливаю водяной знак «${wmText}»`,
    };
  }

  // --- 10. FEATURE 10: Выделение, очистка и буфер ---
  if (/выдели вс[её]/i.test(lower)) {
    return {
      featureId: 'v10',
      matchedFeature: VOICE_FEATURES[9],
      confidence: 0.95,
      action: { type: 'word_command', action: 'select_all' },
      feedbackText: 'Выделен весь текст документа',
    };
  }
  if (/очисти документ|удали весь текст/i.test(lower)) {
    return {
      featureId: 'v10',
      matchedFeature: VOICE_FEATURES[9],
      confidence: 0.95,
      action: { type: 'word_command', action: 'clear' },
      feedbackText: 'Очищаю содержимое документа',
    };
  }
  if (/отмени(?: последнее действие)?|верни назад/i.test(lower)) {
    return {
      featureId: 'v10',
      matchedFeature: VOICE_FEATURES[9],
      confidence: 0.95,
      action: { type: 'word_command', action: 'undo' },
      feedbackText: 'Отменяю последнее действие',
    };
  }
  if (/скопируй (?:вс[её]|текст)/i.test(lower)) {
    return {
      featureId: 'v10',
      matchedFeature: VOICE_FEATURES[9],
      confidence: 0.92,
      action: { type: 'word_command', action: 'copy' },
      feedbackText: 'Копирую текст в буфер обмена',
    };
  }

  // --- 11. FEATURE 11: Навигация по ячейкам Excel ---
  const cellRef = parseExcelCellReference(transcript);
  if (cellRef && /(?:перейди|ячейка|выбери|встань)/i.test(lower)) {
    return {
      featureId: 'v11',
      matchedFeature: VOICE_FEATURES[10],
      confidence: 0.95,
      action: { type: 'excel_select_cell', cell: cellRef },
      feedbackText: `Переход в ячейку ${cellRef}`,
    };
  }
  if (/шаг вниз|вниз на строку/i.test(lower)) {
    return {
      featureId: 'v11',
      matchedFeature: VOICE_FEATURES[10],
      confidence: 0.9,
      action: { type: 'excel_select_cell', cell: 'DOWN' },
      feedbackText: 'Смещение вниз на 1 ячейку',
    };
  }
  if (/шаг вверх|вверх на строку/i.test(lower)) {
    return {
      featureId: 'v11',
      matchedFeature: VOICE_FEATURES[10],
      confidence: 0.9,
      action: { type: 'excel_select_cell', cell: 'UP' },
      feedbackText: 'Смещение вверх на 1 ячейку',
    };
  }
  if (/шаг вправо|вправо на ячейку/i.test(lower)) {
    return {
      featureId: 'v11',
      matchedFeature: VOICE_FEATURES[10],
      confidence: 0.9,
      action: { type: 'excel_select_cell', cell: 'RIGHT' },
      feedbackText: 'Смещение вправо на 1 ячейку',
    };
  }
  if (/шаг влево|влево на ячейку/i.test(lower)) {
    return {
      featureId: 'v11',
      matchedFeature: VOICE_FEATURES[10],
      confidence: 0.9,
      action: { type: 'excel_select_cell', cell: 'LEFT' },
      feedbackText: 'Смещение влево на 1 ячейку',
    };
  }

  // --- 12. FEATURE 12: Ввод данных в ячейку Excel ---
  const cellValTargetMatch = transcript.match(/^(?:запиши|введи|поставь)\s+(.+?)\s+в\s+(?:ячейку\s+)?([a-zа-я]{1,2}\s*\d{1,4})$/i);
  if (cellValTargetMatch && !/формул|сумму|лист|диаграмм/i.test(lower)) {
    const val = cellValTargetMatch[1].trim();
    const targetCell = parseExcelCellReference(cellValTargetMatch[2]) || undefined;
    return {
      featureId: 'v12',
      matchedFeature: VOICE_FEATURES[11],
      confidence: 0.95,
      action: { type: 'excel_set_cell_value', value: val, cell: targetCell },
      feedbackText: `Записываю «${val}» в ячейку ${targetCell || 'Excel'}`,
    };
  }
  const cellValMatch = transcript.match(/^(?:запиши|введи|поставь)\s+(.+?)(?:\s+в ячейку)?$/i);
  if (cellValMatch && !/формул|сумму|лист|диаграмм/i.test(lower)) {
    const val = cellValMatch[1].trim();
    return {
      featureId: 'v12',
      matchedFeature: VOICE_FEATURES[11],
      confidence: 0.92,
      action: { type: 'excel_set_cell_value', value: val },
      feedbackText: `Записываю «${val}» в ячейку ${context.excelActiveCell || 'Excel'}`,
    };
  }

  // --- 13. FEATURE 13: Расчет формул Excel ---
  const formulaRes = buildExcelFormulaFromVoice(transcript, context.excelActiveCell);
  if (formulaRes) {
    return {
      featureId: 'v13',
      matchedFeature: VOICE_FEATURES[12],
      confidence: 0.95,
      action: { type: 'excel_insert_formula', formula: formulaRes.formula, explanation: formulaRes.explanation },
      feedbackText: `Вставляю ${formulaRes.explanation}: ${formulaRes.formula}`,
    };
  }

  // --- 14. FEATURE 14: Управление листами Excel ---
  const sheetCreateMatch = transcript.match(/(?:создай|добавь)\s+(?:новый\s+)?лист\s*(.+)?/i);
  if (sheetCreateMatch) {
    const rawSheetName = (sheetCreateMatch[1] || 'Новый_Лист').trim().replace(/[^a-zA-Z0-9А-Яа-я_ -]/g, '');
    const cleanName = rawSheetName || `Лист_${Date.now().toString().slice(-4)}`;
    return {
      featureId: 'v14',
      matchedFeature: VOICE_FEATURES[13],
      confidence: 0.95,
      action: { type: 'excel_sheet_action', action: 'create', sheetName: cleanName },
      feedbackText: `Создаю новый лист «${cleanName}» в книге Excel`,
    };
  }
  const sheetSelectMatch = transcript.match(/(?:переключи(?:сь)?\s+на|открой)\s+лист\s+(.+)$/i);
  if (sheetSelectMatch) {
    const sheetName = sheetSelectMatch[1].trim();
    return {
      featureId: 'v14',
      matchedFeature: VOICE_FEATURES[13],
      confidence: 0.93,
      action: { type: 'excel_sheet_action', action: 'select', sheetName },
      feedbackText: `Переключаюсь на лист «${sheetName}»`,
    };
  }
  const sheetDeleteMatch = transcript.match(/удали\s+(?:текущий\s+)?лист(?:\s+(.+))?$/i);
  if (sheetDeleteMatch) {
    const sheetName = (sheetDeleteMatch[1] || '').trim();
    return {
      featureId: 'v14',
      matchedFeature: VOICE_FEATURES[13],
      confidence: 0.92,
      action: { type: 'excel_sheet_action', action: 'delete', sheetName },
      feedbackText: sheetName ? `Удаляю лист «${sheetName}»` : 'Удаляю текущий лист Excel',
    };
  }

  // --- 15. FEATURE 15: Построение диаграммы Excel ---
  if (/построй (?:круговую диаграмму|круговой график)|круговая диаграмма/i.test(lower)) {
    return {
      featureId: 'v15',
      matchedFeature: VOICE_FEATURES[14],
      confidence: 0.95,
      action: { type: 'excel_show_chart', chartType: 'pie' },
      feedbackText: 'Строю круговую диаграмму по таблице',
    };
  }
  if (/построй (?:линейный график|линейную диаграмму)|линейный график/i.test(lower)) {
    return {
      featureId: 'v15',
      matchedFeature: VOICE_FEATURES[14],
      confidence: 0.95,
      action: { type: 'excel_show_chart', chartType: 'line' },
      feedbackText: 'Строю линейный график динамики данных',
    };
  }
  if (/построй (?:столбчатую диаграмму|гистограмму|диаграмму|график)|столбчатая диаграмма/i.test(lower)) {
    return {
      featureId: 'v15',
      matchedFeature: VOICE_FEATURES[14],
      confidence: 0.94,
      action: { type: 'excel_show_chart', chartType: 'bar' },
      feedbackText: 'Строю столбчатую диаграмму по таблице',
    };
  }

  // --- 16. FEATURE 16: Озвучивание ячейки Excel ---
  if (/озвучь (?:ячейк[уе]|значение|итог)|прочитай (?:ячейк[уе]|значение)|сколько в ячейке/i.test(lower)) {
    const cellName = context.excelActiveCell || 'A1';
    const val = context.excelActiveCellValue !== undefined && context.excelActiveCellValue !== null ? String(context.excelActiveCellValue) : '0';
    let spokenText = `В ячейке ${cellName} значение: ${val}`;
    const num = parseFloat(val.replace(/\s+/g, '').replace(',', '.'));
    if (!isNaN(num) && Math.abs(num) < 100000000) {
      const words = numberToRussianWords(Math.round(num));
      spokenText += ` (${words})`;
    }
    return {
      featureId: 'v16',
      matchedFeature: VOICE_FEATURES[15],
      confidence: 0.95,
      action: { type: 'speak_text', text: spokenText, source: 'excel_cell' },
      feedbackText: spokenText,
    };
  }

  // --- 17. FEATURE 17: Навигация по слайдам (Спикер-кликер) ---
  if (/следующ(?:ий|его)\s+слайд|впер[её]д/i.test(lower)) {
    return {
      featureId: 'v17',
      matchedFeature: VOICE_FEATURES[16],
      confidence: 0.96,
      action: { type: 'slides_navigate', direction: 'next' },
      feedbackText: 'Переход на следующий слайд',
    };
  }
  if (/предыдущ(?:ий|его)\s+слайд|назад/i.test(lower)) {
    return {
      featureId: 'v17',
      matchedFeature: VOICE_FEATURES[16],
      confidence: 0.96,
      action: { type: 'slides_navigate', direction: 'prev' },
      feedbackText: 'Переход на предыдущий слайд',
    };
  }
  if (/первый слайд/i.test(lower)) {
    return {
      featureId: 'v17',
      matchedFeature: VOICE_FEATURES[16],
      confidence: 0.95,
      action: { type: 'slides_navigate', direction: 'first' },
      feedbackText: 'Переход на первый слайд презентации',
    };
  }
  if (/последний слайд/i.test(lower)) {
    return {
      featureId: 'v17',
      matchedFeature: VOICE_FEATURES[16],
      confidence: 0.95,
      action: { type: 'slides_navigate', direction: 'last' },
      feedbackText: 'Переход на последний слайд',
    };
  }
  const slideNumMatch = lower.match(/(?:перейди\s+на\s+слайд|слайд\s+номер)\s+(\d+)/i);
  if (slideNumMatch) {
    const idx = parseInt(slideNumMatch[1], 10);
    return {
      featureId: 'v17',
      matchedFeature: VOICE_FEATURES[16],
      confidence: 0.95,
      action: { type: 'slides_navigate', direction: 'jump', slideIndex: idx },
      feedbackText: `Переход на слайд ${idx}`,
    };
  }

  // --- 18. FEATURE 18: Добавление слайдов с макетом ---
  if (/(?:добавь|создай)\s+слайд\s+(?:2|две)\s+колонки/i.test(lower)) {
    return {
      featureId: 'v18',
      matchedFeature: VOICE_FEATURES[17],
      confidence: 0.95,
      action: { type: 'slides_add', layout: 'two-column', title: 'Сравнение сценариев' },
      feedbackText: 'Добавляю слайд с макетом «2 колонки»',
    };
  }
  if (/(?:добавь|создай)\s+слайд\s+(?:kpi|кпи|показатели)/i.test(lower)) {
    return {
      featureId: 'v18',
      matchedFeature: VOICE_FEATURES[17],
      confidence: 0.95,
      action: { type: 'slides_add', layout: 'kpi', title: 'Ключевые показатели эффективности' },
      feedbackText: 'Добавляю слайд с макетом «KPI метрики»',
    };
  }
  if (/(?:добавь|создай)\s+слайд\s+(?:матриц[уа]|приоритеты)/i.test(lower)) {
    return {
      featureId: 'v18',
      matchedFeature: VOICE_FEATURES[17],
      confidence: 0.95,
      action: { type: 'slides_add', layout: 'matrix', title: 'Матрица приоритетов 2×2' },
      feedbackText: 'Добавляю слайд с макетом «Матрица 2×2»',
    };
  }
  if (/(?:добавь|создай)\s+слайд\s+титульный/i.test(lower)) {
    return {
      featureId: 'v18',
      matchedFeature: VOICE_FEATURES[17],
      confidence: 0.95,
      action: { type: 'slides_add', layout: 'title', title: 'Новая презентация' },
      feedbackText: 'Добавляю титульный слайд',
    };
  }
  if (/(?:добавь|создай)\s+(?:новый\s+)?слайд/i.test(lower)) {
    return {
      featureId: 'v18',
      matchedFeature: VOICE_FEATURES[17],
      confidence: 0.92,
      action: { type: 'slides_add', layout: 'bullets', title: 'Основные тезисы' },
      feedbackText: 'Добавляю слайд с тезисами',
    };
  }

  // --- 19. FEATURE 19: Смена темы презентации ---
  if (/(?:тема|смени тему на)\s+(?:изумруд|emerald)/i.test(lower)) {
    return {
      featureId: 'v19',
      matchedFeature: VOICE_FEATURES[18],
      confidence: 0.96,
      action: { type: 'slides_theme', themeId: 'emerald', themeName: 'Изумруд (ESG)' },
      feedbackText: 'Тема презентации изменена на «Изумруд»',
    };
  }
  if (/(?:тема|смени тему на)\s+(?:сапфир|синий|blue)/i.test(lower)) {
    return {
      featureId: 'v19',
      matchedFeature: VOICE_FEATURES[18],
      confidence: 0.96,
      action: { type: 'slides_theme', themeId: 'executive', themeName: 'Деловой Сапфир' },
      feedbackText: 'Тема презентации изменена на «Деловой Сапфир»',
    };
  }
  if (/(?:тема|смени тему на)\s+(?:т[ёе]мн(?:ая|ую)\s+студи[юя]|midnight)/i.test(lower)) {
    return {
      featureId: 'v19',
      matchedFeature: VOICE_FEATURES[18],
      confidence: 0.96,
      action: { type: 'slides_theme', themeId: 'midnight', themeName: 'Тёмная Студия' },
      feedbackText: 'Тема презентации изменена на «Тёмная Студия»',
    };
  }
  if (/(?:тема|смени тему на)\s+(?:кримсон|рубин|бордовый)/i.test(lower)) {
    return {
      featureId: 'v19',
      matchedFeature: VOICE_FEATURES[18],
      confidence: 0.96,
      action: { type: 'slides_theme', themeId: 'crimson', themeName: 'Кримсон Бордо' },
      feedbackText: 'Тема презентации изменена на «Кримсон Бордо»',
    };
  }
  if (/(?:тема|смени тему на)\s+(?:бумага|paper|минимализм)/i.test(lower)) {
    return {
      featureId: 'v19',
      matchedFeature: VOICE_FEATURES[18],
      confidence: 0.96,
      action: { type: 'slides_theme', themeId: 'paper', themeName: 'Чистая Бумага' },
      feedbackText: 'Тема презентации изменена на «Чистая Бумага»',
    };
  }
  if (/(?:тема|смени тему на)\s+(?:черт[ёе]ж|инженерная|blueprint)/i.test(lower)) {
    return {
      featureId: 'v19',
      matchedFeature: VOICE_FEATURES[18],
      confidence: 0.96,
      action: { type: 'slides_theme', themeId: 'blueprint', themeName: 'Инженерный Чертёж' },
      feedbackText: 'Тема презентации изменена на «Инженерный Чертёж»',
    };
  }

  // --- 20. FEATURE 20: Суфлёр заметок спикера ---
  if (/(?:прочитай|озвучь)\s+заметки|подсказка(?:\s+спикеру)?|суфл[её]р/i.test(lower)) {
    const rawNotes = context.activeSlideNotes || 'У текущего слайда нет заметок докладчика.';
    return {
      featureId: 'v20',
      matchedFeature: VOICE_FEATURES[19],
      confidence: 0.96,
      action: { type: 'speak_text', text: rawNotes, source: 'slides_notes' },
      feedbackText: 'Озвучиваю заметки докладчика',
    };
  }

  // --- Fallback: treat unrecognized text as natural language AI document instruction ---
  return {
    confidence: 0.5,
    action: { type: 'ai_prompt', prompt: transcript },
    feedbackText: `Команда не распознана локально, передаю в ИИ-ассистент: «${transcript}»`,
  };
}

// ============================================================================
// Web Audio Procedural Sound Synthesizer (Chimes)
// ============================================================================

let sharedAudioContext: AudioContext | null = null;

function getAudioContext(): AudioContext | null {
  if (typeof window === 'undefined') return null;
  try {
    const AudioCtx = window.AudioContext || (window as unknown as { webkitAudioContext: typeof AudioContext }).webkitAudioContext;
    if (!AudioCtx) return null;
    if (!sharedAudioContext || sharedAudioContext.state === 'closed') {
      sharedAudioContext = new AudioCtx();
    }
    if (sharedAudioContext.state === 'suspended') {
      sharedAudioContext.resume().catch(() => {});
    }
    return sharedAudioContext;
  } catch {
    return null;
  }
}

/**
 * Plays procedural UI sound chimes using Web Audio API without any external mp3 files.
 */
export function playVoiceChime(type: 'listening' | 'success' | 'error' | 'click'): void {
  const ctx = getAudioContext();
  if (!ctx) return;

  try {
    const now = ctx.currentTime;
    const osc = ctx.createOscillator();
    const gain = ctx.createGain();
    osc.connect(gain);
    gain.connect(ctx.destination);

    if (type === 'listening') {
      // Two rising gentle beeps (440Hz -> 880Hz)
      osc.type = 'sine';
      osc.frequency.setValueAtTime(440, now);
      osc.frequency.exponentialRampToValueAtTime(880, now + 0.08);
      gain.gain.setValueAtTime(0.001, now);
      gain.gain.exponentialRampToValueAtTime(0.08, now + 0.02);
      gain.gain.exponentialRampToValueAtTime(0.001, now + 0.09);
      osc.start(now);
      osc.stop(now + 0.09);
    } else if (type === 'success') {
      // Pleasant harmonic chord (C5 -> E5 -> G5)
      osc.type = 'triangle';
      osc.frequency.setValueAtTime(523.25, now); // C5
      osc.frequency.setValueAtTime(659.25, now + 0.06); // E5
      osc.frequency.setValueAtTime(783.99, now + 0.12); // G5
      gain.gain.setValueAtTime(0.001, now);
      gain.gain.exponentialRampToValueAtTime(0.09, now + 0.02);
      gain.gain.exponentialRampToValueAtTime(0.001, now + 0.22);
      osc.start(now);
      osc.stop(now + 0.22);
    } else if (type === 'error') {
      // Low dual thud (220Hz -> 160Hz)
      osc.type = 'sawtooth';
      osc.frequency.setValueAtTime(220, now);
      osc.frequency.exponentialRampToValueAtTime(140, now + 0.15);
      gain.gain.setValueAtTime(0.001, now);
      gain.gain.exponentialRampToValueAtTime(0.06, now + 0.02);
      gain.gain.exponentialRampToValueAtTime(0.001, now + 0.16);
      osc.start(now);
      osc.stop(now + 0.16);
    } else {
      // Subtle click
      osc.type = 'sine';
      osc.frequency.setValueAtTime(1200, now);
      gain.gain.setValueAtTime(0.04, now);
      gain.gain.exponentialRampToValueAtTime(0.001, now + 0.03);
      osc.start(now);
      osc.stop(now + 0.03);
    }
  } catch {
    // Ignore audio autoplay restrictions
  }
}

// ============================================================================
// Web Speech Synthesis (Text-to-Speech)
// ============================================================================

export interface VoiceTtsOptions {
  lang?: string;
  rate?: number;
  pitch?: number;
  onStart?: () => void;
  onEnd?: () => void;
  onError?: (err: unknown) => void;
}

export function isSpeechSynthesisSupported(): boolean {
  return typeof window !== 'undefined' && 'speechSynthesis' in window;
}

export function stopSpeaking(): void {
  if (typeof window !== 'undefined' && window.speechSynthesis) {
    window.speechSynthesis.cancel();
  }
}

export function pauseSpeaking(): void {
  if (typeof window !== 'undefined' && window.speechSynthesis) {
    window.speechSynthesis.pause();
  }
}

export function resumeSpeaking(): void {
  if (typeof window !== 'undefined' && window.speechSynthesis) {
    window.speechSynthesis.resume();
  }
}

/**
 * Speaks text using Web Speech Synthesis with automatic Russian voice selection.
 */
export function speakVoiceText(text: string, options: VoiceTtsOptions = {}): boolean {
  if (!isSpeechSynthesisSupported()) return false;
  if (!text || !text.trim()) return false;

  try {
    stopSpeaking();
    const utterance = new SpeechSynthesisUtterance(text.trim());
    utterance.lang = options.lang || 'ru-RU';
    utterance.rate = options.rate !== undefined ? options.rate : 1.0;
    utterance.pitch = options.pitch !== undefined ? options.pitch : 1.0;

    // Pick best available Russian voice
    const voices = window.speechSynthesis.getVoices();
    const ruVoice = voices.find(
      (v) => v.lang.startsWith('ru') || v.name.toLowerCase().includes('russian') || v.name.toLowerCase().includes('рус')
    );
    if (ruVoice) {
      utterance.voice = ruVoice;
    }

    if (options.onStart) utterance.onstart = () => options.onStart?.();
    if (options.onEnd) utterance.onend = () => options.onEnd?.();
    if (options.onError) utterance.onerror = (e) => options.onError?.(e);

    window.speechSynthesis.speak(utterance);
    return true;
  } catch {
    return false;
  }
}

// ============================================================================
// Web Speech Recognition Wrapper & Capability Detection
// ============================================================================

export function isSpeechRecognitionSupported(): boolean {
  if (typeof window === 'undefined') return false;
  const w = window as unknown as {
    SpeechRecognition?: unknown;
    webkitSpeechRecognition?: unknown;
  };
  return Boolean(w.SpeechRecognition || w.webkitSpeechRecognition);
}

export interface VoiceRecognitionHandlers {
  onStart?: () => void;
  onInterim?: (transcript: string) => void;
  onFinal?: (transcript: string) => void;
  onError?: (errorMessage: string) => void;
  onEnd?: () => void;
}

export interface VoiceRecognitionController {
  start: () => void;
  stop: () => void;
  abort: () => void;
  isListening: () => boolean;
}

/**
 * Creates an instance of browser SpeechRecognition with unified fallback handling.
 */
export function createSpeechRecognitionSession(
  handlers: VoiceRecognitionHandlers,
  lang: string = 'ru-RU'
): VoiceRecognitionController | null {
  if (typeof window === 'undefined') return null;

  const w = window as unknown as {
    SpeechRecognition?: new () => SpeechRecognitionInstance;
    webkitSpeechRecognition?: new () => SpeechRecognitionInstance;
  };

  const SpeechRecConstructor = w.SpeechRecognition || w.webkitSpeechRecognition;
  if (!SpeechRecConstructor) return null;

  interface SpeechRecognitionInstance {
    continuous: boolean;
    interimResults: boolean;
    lang: string;
    onstart: (() => void) | null;
    onresult: ((event: SpeechRecognitionEvent) => void) | null;
    onerror: ((event: { error: string; message?: string }) => void) | null;
    onend: (() => void) | null;
    start: () => void;
    stop: () => void;
    abort: () => void;
  }

  interface SpeechRecognitionEvent {
    resultIndex: number;
    results: Array<{
      isFinal: boolean;
      0: { transcript: string; confidence: number };
    }>;
  }

  try {
    const recognition = new SpeechRecConstructor();
    recognition.continuous = true;
    recognition.interimResults = true;
    recognition.lang = lang;

    let listening = false;

    recognition.onstart = () => {
      listening = true;
      playVoiceChime('listening');
      handlers.onStart?.();
    };

    recognition.onresult = (event: SpeechRecognitionEvent) => {
      let interim = '';
      for (let i = event.resultIndex; i < event.results.length; ++i) {
        const item = event.results[i];
        if (item.isFinal) {
          const finalTranscript = item[0].transcript.trim();
          if (finalTranscript) {
            handlers.onFinal?.(finalTranscript);
          }
        } else {
          interim += item[0].transcript;
        }
      }
      if (interim) {
        handlers.onInterim?.(interim);
      }
    };

    recognition.onerror = (e) => {
      if (e.error === 'no-speech') {
        // Normal silence timeout
        return;
      }
      playVoiceChime('error');
      handlers.onError?.(`Ошибка распознавания: ${e.error || 'неизвестно'}`);
    };

    recognition.onend = () => {
      listening = false;
      handlers.onEnd?.();
    };

    return {
      start: () => {
        try {
          recognition.start();
        } catch {
          // Already running
        }
      },
      stop: () => {
        try {
          recognition.stop();
        } catch {
          // Already stopped
        }
      },
      abort: () => {
        try {
          recognition.abort();
        } catch {
          // Already aborted
        }
      },
      isListening: () => listening,
    };
  } catch {
    return null;
  }
}
