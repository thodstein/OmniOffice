/**
 * Offline Russian + English Hunspell Spellcheck Engine powered by `nspell`.
 * Runs 100% locally with zero network requests, supports Russian & English morphology,
 * custom user dictionaries in localStorage, and tag-safe HTML replacement.
 */
import nspell from 'nspell';

export interface SpellingIssue {
  word: string;
  normalized: string;
  count: number;
  suggestions: string[];
  context: string;
  language: 'ru' | 'en';
}

export interface SpellAuditResult {
  totalWords: number;
  checkedWords: number;
  issues: SpellingIssue[];
}

const CUSTOM_DICT_KEY = 'omnioffice_custom_dictionary_v1';

// Compact genuine Hunspell AFF rules covering common Russian inflections (nouns, adjectives, verbs)
const RU_AFF = `SET UTF-8
TRY оеаинтсрвлкмдпуяыьгзбчйхжшюцщэфёъ

SFX A Y 9
SFX A 0 а .
SFX A 0 у .
SFX A 0 ом .
SFX A 0 е .
SFX A 0 ы .
SFX A 0 ов .
SFX A 0 ам .
SFX A 0 ами .
SFX A 0 ах .

SFX B Y 9
SFX B а ы а
SFX B а е а
SFX B а у а
SFX B а ой а
SFX B а ам а
SFX B а ами а
SFX B а ах а
SFX B а и а
SFX B я и я

SFX C Y 10
SFX C ие ия ие
SFX C ие ию ие
SFX C ие ием ие
SFX C ие ии ие
SFX C ие ий ие
SFX C ие иям ие
SFX C ие иями ие
SFX C ие иях ие
SFX C ость ости ость
SFX C ость остью ость

SFX D Y 14
SFX D ый ого ый
SFX D ый ому ый
SFX D ый ым ый
SFX D ый ом ый
SFX D ый ая ый
SFX D ый ой ый
SFX D ый ую ый
SFX D ый ое ый
SFX D ый ые ый
SFX D ый ых ый
SFX D ый ыми ый
SFX D ий его ий
SFX D ий ая ий
SFX D ий ие ий

SFX V Y 10
SFX V ать ает ать
SFX V ать ают ать
SFX V ать ал ать
SFX V ать ала ать
SFX V ать али ать
SFX V ить ит ить
SFX V ить ят ить
SFX V ить ил ить
SFX V ить или ить
SFX V ть ся ть
`;

const RU_WORDS_RAW = `
привет/A здравствуйте спасибо пожалуйста хорошо отлично
документ/A текст/A файл/A папка/B проект/A план/A отчёт/A отчет/A
договор/A контракт/A акт/A счёт/A счет/A оплата/B налог/A ставка/B сумма/B итог/A
бюджет/A расход/A доход/A прибыль выручка/B маржа/B баланс/A актив/A капитал/A
таблица/B строка/B столбец ячейка/B формула/B график/A диаграмма/B лист/A книга/B
слайд/A презентация/B макет/A тема/B шрифт/A заголовок абзац/A список/A цитата/B
компания/B клиент/A заказчик/A поставщик/A партнёр/A партнер/A директор/A менеджер/A
сотрудник/A команда/B отдел/A офис/A филиал/A адрес/A телефон/A почта/B сайт/A
работа/B задача/B цель/C срок/A этап/A результат/A проверка/B аудит/A анализ/A
контроль статус/A приоритет/A риск/A оценка/B метрика/B показатель
система/B платформа/B сервис/A модуль/A движок/A ядро/A интерфейс/A экран/A окно
кнопка/B панель меню поиск/A фильтр/A настройка/B параметр/A версия/B копия/B
данные база/B сервер/A облако/A диск/A память сеть трафик/A доступ/A ключ/A пароль
защита/B шифрование/C безопасность/C конфиденциальность/C приватность/C
подпись печать штамп/A реквизит/A инн кпп огрн бик ндс рубль копейка/B
квартал/A месяц/A неделя/B день год время дата/B период/A календарь
январь февраль март апрель май июнь июль август сентябрь октябрь ноябрь декабрь
понедельник вторник среда четверг пятница суббота воскресенье
спецификация/B требование/C архитектура/B интеграция/B реализация/B разработка/B
тестирование/C внедрение/C развёртывание/C развертывание/C обновление/C сборка/B
приложение/C программа/B пакет/A редактор/A инструмент/A функция/B команда/B
голос/A микрофон/A диктовка/B озвучивание/C чтение/C суфлёр/A суфлер/A
экспорт/A импорт/A бэкап/A резерв/A сохранение/C восстановление/C синхронизация/B
локальный/D нативный/D автономный/D рабочий/D главный/D новый/D базовый/D полный/D
быстрый/D чистый/D точный/D единый/D общий/D важный/D ключевой/D квартальный/D
финансовый/D деловой/D корпоративный/D текстовый/D электронный/D векторный/D
мобильный/D настольный/D облачный/D локально нативно автономно быстро точно
создать/V открыть/V закрыть/V сохранить/V удалить/V добавить/V изменить/V исправить/V
проверить/V настроить/V собрать/V запустить/V остановить/V переключить/V выполнить/V
вставить/V скопировать/V вырезать/V отменить/V повторить/V найти/V заменить/V
посчитать/V построить/V показать/V скрыть/V скачать/V загрузить/V отправить/V
работать/V редактировать/V форматировать/V экспортировать/V импортировать/V
использовать/V поддерживать/V обеспечивать/V включать/V содержать/V
это этот эта эти для при без над под про через между после перед также однако
если чтобы когда пока где куда откуда почему зачем здесь там всегда никогда
очень более менее самый каждый любой другой такой весь вся всё все наш ваш мой
или либо но зато хотя потому что так как например включая включая
один два три четыре пять шесть семь восемь девять десять сто тысяча миллион
первый/D второй/D третий/D четвёртый/D четвертый/D пятый/D последний/D следующий/D предыдущий/D
возможности форматы платформы задачи функции правила условия разделы пункты
сравнение/C описание/C решение/C управление/C хранение/C форматирование/C
зависимость/C производительность/C скорость/C готовность/C точность/C надёжность/C надежность/C
пользователя пользователей пользователь/A устройство/A устройства устройств
компьютер/A телефон/A планшет/A браузер/A процесс/A схема/B структура/B карта/B
инфраструктура/B инженерия/B дизайн/A маркетинг/A продажа/B закупка/B логистика/B
совет/A подсказка/B заметка/B комментарий/A правка/B рецензия/B оглавление/C
замечание/C ошибка/B предупреждение/C опечатка/B орфография/B грамматика/B типографика/B
библиотека/B шаблон/A стандарт/A формат/A архив/A каталог/A реестр/A журнал/A
инспектор/A ассистент/A копилот/A агент/A сценарий/A макрос/A скрипт/A
выручка расходы доходы экономия перерасход отклонение среднее значение количество
установочные файлы напрямую открытый открытом полной поддержкой сохраняются
минимальное потребление вместо привязки облаку нативные сервисов
контрольный список кликните любой абзац ячейку выше чтобы как настольном
офисный/D таблиц ядре устройстве форматирования экспорта списки изображения
навигация формул сценарии макросы нативными графиками таблицами образец слайдов
стилей задач зависимости ключевые рабочем рабочего выполнить выполнены срок рамках
бюджета показать добавить изменить удалить отправить скачать открыть сохранить
`.trim();

// Compact genuine Hunspell AFF + DIC for English
const EN_AFF = `SET UTF-8
TRY esianrtolcdugmphbyfvkwzESIANRTOLCDUGMPHBYFVKWZ

SFX S Y 2
SFX S 0 s [^sxz]
SFX S 0 es [sxz]

SFX D Y 3
SFX D 0 d e
SFX D 0 ed [^ey]
SFX D y ied y

SFX G Y 2
SFX G e ing e
SFX G 0 ing [^e]
`;

const EN_WORDS_RAW = `
document/S text/S file/S folder/S project/S plan/S report/S table/S chart/S slide/S
office/S word/S excel/S powerpoint/S presentation/S spreadsheet/S workbook/S sheet/S
formula/S function/S cell/S column/S row/S range/S value/S total/S sum/S average/S
budget/S revenue/S profit/S cost/S expense/S invoice/S tax/S price/S amount/S
company/S client/S customer/S partner/S team/S manager/S user/S system/S platform/S
module/S engine/S core/S native/S local/S offline/S cloud/S sync/S backup/S vault/S
export/S/D/G import/S/D/G save/S/D/G open/S/D/G edit/S/D/G create/S/D/G delete/S/D/G
update/S/D/G build/S/G test/S/D/G check/S/D/G verify/S/D/G search/S/D/G filter/S/D/G
format/S/G style/S/D/G theme/S/D layout/S template/S diagram/S workflow/S process/S
voice/S speech/S audio/S model/S spell/S/D/G dictionary/S grammar/S preview/S/D/G
windows android linux macos rust tauri react typescript javascript vite html css svg pdf
docx xlsx xls ods pptx csv json yaml xml md zip exe msi apk aab dmg deb png jpg ico
webdav webrtc crdt yjs whisper onnx wasm hyperformula tiptap konva mermaid katex chartjs
echarts alasql nspell mammoth pptxgenjs sheetjs wysiwyg omnioffice omniword omniexcel
omnislides omnicore copilot gemini ollama what if
hello world welcome please thank thanks good great ready done status active error warning
the and for with from that this have will your our their about into over under more less
`.trim();

// Common high-frequency Russian typo corrections for instant deterministic suggestions
const COMMON_RU_TYPO_HINTS: Record<string, string[]> = {
  приветсвую: ['приветствую'],
  докумнет: ['документ'],
  докумнета: ['документа'],
  докумнеты: ['документы'],
  таблитца: ['таблица'],
  формола: ['формула'],
  призентация: ['презентация'],
  презинтация: ['презентация'],
  компанияя: ['компания'],
  бухгалтерияя: ['бухгалтерия'],
  интегратция: ['интеграция'],
  догвор: ['договор'],
  бюджт: ['бюджет'],
  отчт: ['отчёт', 'отчет'],
  проэкт: ['проект'],
  оффис: ['офис'],
  эксель: ['Excel'],
  ворд: ['Word'],
  проверкка: ['проверка'],
  орфографияя: ['орфография'],
  синхранизация: ['синхронизация'],
  конфеденциально: ['конфиденциально'],
  конфиденционально: ['конфиденциально'],
  пожалуста: ['пожалуйста'],
  здраствуйте: ['здравствуйте'],
  каледарь: ['календарь'],
  менеждер: ['менеджер'],
  деректор: ['директор'],
  клинет: ['клиент'],
  резльтат: ['результат'],
  расходыы: ['расходы'],
  выручкка: ['выручка'],
};

function buildDicString(rawWords: string): string {
  const words = rawWords
    .split(/\s+/)
    .map((w) => w.trim())
    .filter(Boolean);
  return `${words.length}\n${words.join('\n')}\n`;
}

type NSpellInstance = ReturnType<typeof nspell>;

let ruSpellInstance: NSpellInstance | null = null;
let enSpellInstance: NSpellInstance | null = null;

function getSpellers(): { ru: NSpellInstance; en: NSpellInstance } {
  if (!ruSpellInstance) {
    ruSpellInstance = nspell(RU_AFF, buildDicString(RU_WORDS_RAW));
    for (const w of loadCustomDictionary()) {
      ruSpellInstance.add(w);
    }
  }
  if (!enSpellInstance) {
    enSpellInstance = nspell(EN_AFF, buildDicString(EN_WORDS_RAW));
    for (const w of loadCustomDictionary()) {
      enSpellInstance.add(w);
    }
  }
  return { ru: ruSpellInstance, en: enSpellInstance };
}

export function loadCustomDictionary(): string[] {
  try {
    if (typeof localStorage === 'undefined') return [];
    const raw = localStorage.getItem(CUSTOM_DICT_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed.filter((x): x is string => typeof x === 'string') : [];
  } catch {
    return [];
  }
}

export function addWordToCustomDictionary(word: string): string[] {
  const clean = word.trim();
  if (!clean) return loadCustomDictionary();
  const { ru, en } = getSpellers();
  ru.add(clean);
  ru.add(clean.toLowerCase());
  en.add(clean);
  en.add(clean.toLowerCase());

  const existing = loadCustomDictionary();
  if (!existing.some((w) => w.toLowerCase() === clean.toLowerCase())) {
    const next = [...existing, clean];
    try {
      if (typeof localStorage !== 'undefined') {
        localStorage.setItem(CUSTOM_DICT_KEY, JSON.stringify(next));
      }
    } catch {
      // ignore storage errors
    }
    return next;
  }
  return existing;
}

function isCyrillicWord(word: string): boolean {
  return /[а-яё]/i.test(word);
}

function isLatinWord(word: string): boolean {
  return /^[a-z]+$/i.test(word);
}

function shouldSkipToken(token: string): boolean {
  if (token.length < 3) return true;
  if (/\d/.test(token)) return true;
  // Skip ALL-CAPS acronyms (KPI, НДС, ИНН, HTML, REST, API, ARM64)
  if (token === token.toUpperCase() && token.length <= 8) return true;
  // Skip mixed-script or CamelCase product identifiers (OmniOffice, PptxGenJS, SheetJS, HyperFormula)
  if (/[a-z][A-Z]/.test(token) || /[а-яё][А-ЯЁ]/.test(token)) return true;
  if (isCyrillicWord(token) && /[a-z]/i.test(token)) return true;
  return false;
}

/**
 * Checks whether a single word is valid in the offline Russian/English Hunspell dictionaries
 * or custom user dictionary.
 */
export function checkWordSpelling(word: string): boolean {
  const clean = word.trim();
  if (!clean || shouldSkipToken(clean)) return true;
  const lower = clean.toLowerCase();
  if (COMMON_RU_TYPO_HINTS[lower]) return false;

  const { ru, en } = getSpellers();
  if (isCyrillicWord(clean)) {
    return ru.correct(clean) || ru.correct(lower) || ru.correct(lower.replace(/ё/g, 'е'));
  }
  if (isLatinWord(clean)) {
    return en.correct(clean) || en.correct(lower);
  }
  return true;
}

/**
 * Returns ranked spelling correction suggestions for a misspelled word.
 */
export function suggestSpellingCorrections(word: string, limit = 5): string[] {
  const clean = word.trim();
  if (!clean) return [];
  const lower = clean.toLowerCase();
  const seeded = COMMON_RU_TYPO_HINTS[lower] ? [...COMMON_RU_TYPO_HINTS[lower]] : [];

  const { ru, en } = getSpellers();
  const raw = isCyrillicWord(clean) ? ru.suggest(lower) : en.suggest(lower);

  const merged: string[] = [];
  const seen = new Set<string>();
  const isCapitalized = clean[0] === clean[0].toUpperCase() && clean[0] !== clean[0].toLowerCase();

  for (const cand of [...seeded, ...raw]) {
    const formatted =
      isCapitalized && cand.length > 0 && cand[0] === cand[0].toLowerCase()
        ? cand[0].toUpperCase() + cand.slice(1)
        : cand;
    const key = formatted.toLowerCase();
    if (!seen.has(key) && key !== lower) {
      seen.add(key);
      merged.push(formatted);
    }
    if (merged.length >= limit) break;
  }
  return merged;
}

/**
 * Audits plain text for Russian and English spelling errors using `nspell` (Hunspell).
 * Uses conservative high-precision matching: flags words that fail Hunspell AND have
 * plausible edit-distance suggestions (or explicit known typos) so domain jargon doesn't spam false positives.
 */
export function auditTextSpelling(plainText: string, maxIssues = 40): SpellAuditResult {
  const text = (plainText || '')
    .replace(/https?:\/\/\S+/gi, ' ')
    .replace(/[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}/gi, ' ')
    .replace(/\{\{[^}]+\}\}/g, ' ');

  const tokenRegex = /[A-Za-zА-Яа-яЁё]+(?:-[A-Za-zА-Яа-яЁё]+)*/g;
  let totalWords = 0;
  let checkedWords = 0;

  const issueMap = new Map<string, SpellingIssue>();
  let match: RegExpExecArray | null;

  while ((match = tokenRegex.exec(text)) !== null) {
    const token = match[0];
    totalWords += 1;
    if (shouldSkipToken(token)) continue;
    checkedWords += 1;

    if (checkWordSpelling(token)) continue;

    const norm = token.toLowerCase();
    const existing = issueMap.get(norm);
    if (existing) {
      existing.count += 1;
      continue;
    }

    const suggestions = suggestSpellingCorrections(token, 4);
    // High-precision guard: report if we have close Hunspell/typo suggestions OR obvious repeated-letter typo (e.g. "проверкка")
    const hasTripleRepeat = /(.)\1\1/i.test(norm);
    const hasDoubleEndingTypo = /([а-яё])\1$/i.test(norm) && norm.length > 5;
    if (suggestions.length === 0 && !hasTripleRepeat && !hasDoubleEndingTypo) {
      continue;
    }

    const start = Math.max(0, match.index - 24);
    const end = Math.min(text.length, match.index + token.length + 28);
    const context = text.slice(start, end).replace(/\s+/g, ' ').trim();

    issueMap.set(norm, {
      word: token,
      normalized: norm,
      count: 1,
      suggestions,
      context: `${start > 0 ? '…' : ''}${context}${end < text.length ? '…' : ''}`,
      language: isCyrillicWord(token) ? 'ru' : 'en',
    });

    if (issueMap.size >= maxIssues) break;
  }

  return {
    totalWords,
    checkedWords,
    issues: Array.from(issueMap.values()).sort((a, b) => b.count - a.count),
  };
}

/**
 * Replaces a misspelled word inside HTML text nodes only, preserving all HTML tags & attributes.
 */
export function replaceMisspelledWordInHtml(
  html: string,
  wrongWord: string,
  replacement: string
): { html: string; replacements: number } {
  if (!html || !wrongWord) return { html, replacements: 0 };
  const escaped = wrongWord.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const wordRe = new RegExp(`(?<![A-Za-zА-Яа-яЁё])${escaped}(?![A-Za-zА-Яа-яЁё])`, 'gi');
  let replacements = 0;

  // Split by HTML tags and only modify text segments
  const parts = html.split(/(<[^>]+>)/g);
  const next = parts
    .map((part) => {
      if (part.startsWith('<') && part.endsWith('>')) return part;
      return part.replace(wordRe, (found) => {
        replacements += 1;
        const wasCap = found[0] === found[0].toUpperCase() && found[0] !== found[0].toLowerCase();
        if (wasCap && replacement.length > 0 && replacement[0] === replacement[0].toLowerCase()) {
          return replacement[0].toUpperCase() + replacement.slice(1);
        }
        return replacement;
      });
    })
    .join('');

  return { html: next, replacements };
}
