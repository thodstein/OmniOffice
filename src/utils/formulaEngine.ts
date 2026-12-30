import {
  buildMergedExcelFunctionCatalog,
  evaluateCellWithHyperFormula,
} from './hyperFormulaBridge';

export type CellGrid = Record<string, string>;
export type NamedRangesMap = Record<string, string>;

export type ExcelFunctionCategory =
  | 'Математика'
  | 'Статистика'
  | 'Финансы'
  | 'Поиск и ссылки'
  | 'Логика'
  | 'Текст'
  | 'Дата и время'
  | 'Информация'
  | 'Инженерные';

export interface ExcelFunctionDoc {
  name: string;
  ruAlias?: string;
  category: ExcelFunctionCategory;
  signature: string;
  description: string;
  example: string;
}

export const RU_EXCEL_FUNCTION_ALIASES: Record<string, string> = {
  'СУММ': 'SUM',
  'СУММЕСЛИ': 'SUMIF',
  'СУММЕСЛИМН': 'SUMIFS',
  'СУММПРОИЗВ': 'SUMPRODUCT',
  'СУММКВ': 'SUMSQ',
  'ПРОИЗВЕД': 'PRODUCT',
  'ОКРУГЛ': 'ROUND',
  'ОКРУГЛВВЕРХ': 'ROUNDUP',
  'ОКРУГЛВНИЗ': 'ROUNDDOWN',
  'ОКРУГЛТ': 'MROUND',
  'ОКРВНИЗ': 'FLOOR',
  'ОКРВВЕРХ': 'CEILING',
  'ЦЕЛОЕ': 'INT',
  'ОТБР': 'TRUNC',
  'ЧЁТН': 'EVEN',
  'ЧЕТН': 'EVEN',
  'НЕЧЁТ': 'ODD',
  'НЕЧЕТ': 'ODD',
  'КОРЕНЬ': 'SQRT',
  'СТЕПЕНЬ': 'POWER',
  'ОСТАТ': 'MOD',
  'ЧАСТНОЕ': 'QUOTIENT',
  'ФАКТР': 'FACT',
  'ЧИСЛКОМБ': 'COMBIN',
  'ПЕРЕСТ': 'PERMUT',
  'НОД': 'GCD',
  'НОК': 'LCM',
  'ПИ': 'PI',
  'РАДИАНЫ': 'RADIANS',
  'ГРАДУСЫ': 'DEGREES',
  'СЛЧИС': 'RAND',
  'СЛУЧМЕЖДУ': 'RANDBETWEEN',
  'ЗНАК': 'SIGN',
  'СРЗНАЧ': 'AVERAGE',
  'СРЗНАЧЕСЛИ': 'AVERAGEIF',
  'СРЗНАЧЕСЛИМН': 'AVERAGEIFS',
  'МЕДИАНА': 'MEDIAN',
  'МОДА': 'MODE',
  'МИН': 'MIN',
  'МАКС': 'MAX',
  'МИНЕСЛИ': 'MINIFS',
  'МАКСЕСЛИ': 'MAXIFS',
  'СЧЁТ': 'COUNT',
  'СЧЕТ': 'COUNT',
  'СЧЁТЗ': 'COUNTA',
  'СЧЕТЗ': 'COUNTA',
  'СЧИТАТЬПУСТОТЫ': 'COUNTBLANK',
  'СЧЁТЕСЛИ': 'COUNTIF',
  'СЧЕТЕСЛИ': 'COUNTIF',
  'СЧЁТЕСЛИМН': 'COUNTIFS',
  'СЧЕТЕСЛИМН': 'COUNTIFS',
  'СТАНДОТКЛОН': 'STDEV',
  'ДИСП': 'VAR',
  'СРГЕОМ': 'GEOMEAN',
  'СРГАРМ': 'HARMEAN',
  'СРОТКЛ': 'AVEDEV',
  'РАНГ': 'RANK',
  'НАИБОЛЬШИЙ': 'LARGE',
  'НАИМЕНЬШИЙ': 'SMALL',
  'ПЕРСЕНТИЛЬ': 'PERCENTILE',
  'КВАРТИЛЬ': 'QUARTILE',
  'КОРРЕЛ': 'CORREL',
  'НАКЛОН': 'SLOPE',
  'ОТРЕЗОК': 'INTERCEPT',
  'ПРЕДСКАЗ': 'FORECAST',
  'ПЛТ': 'PMT',
  'БС': 'FV',
  'ПС': 'PV',
  'ЧПС': 'NPV',
  'ВСД': 'IRR',
  'ЧИСТВНДОХ': 'XIRR',
  'ЧИСТНЗ': 'XNPV',
  'МВСД': 'MIRR',
  'КПЕР': 'NPER',
  'СТАВКА': 'RATE',
  'ПРПЛТ': 'IPMT',
  'ОСПЛТ': 'PPMT',
  'АПЛ': 'SLN',
  'ФУО': 'DB',
  'АСЧ': 'SYD',
  'ДДОБ': 'DDB',
  'ЭФФЕКТ': 'EFFECT',
  'НОМИНАЛ': 'NOMINAL',
  'ВПР': 'VLOOKUP',
  'ГПР': 'HLOOKUP',
  'ПРОСМОТРX': 'XLOOKUP',
  'ПРОСМОТРХ': 'XLOOKUP',
  'ИНДЕКС': 'INDEX',
  'ПОИСКПОЗ': 'MATCH',
  'ВЫБОР': 'CHOOSE',
  'ЧСТРОК': 'ROWS',
  'ЧИСЛСТОЛБ': 'COLUMNS',
  'ЕСЛИ': 'IF',
  'ЕСЛИМН': 'IFS',
  'ПЕРЕКЛЮЧ': 'SWITCH',
  'И': 'AND',
  'ИЛИ': 'OR',
  'ИСКЛИЛИ': 'XOR',
  'НЕ': 'NOT',
  'ЕСЛИОШИБКА': 'IFERROR',
  'ЕСНД': 'IFNA',
  'СЦЕП': 'CONCAT',
  'СЦЕПИТЬ': 'CONCATENATE',
  'ОБЪЕДИНИТЬ': 'TEXTJOIN',
  'ПОДСТАВИТЬ': 'SUBSTITUTE',
  'ЗАМЕНИТЬ': 'REPLACE',
  'НАЙТИ': 'FIND',
  'ПОИСК': 'SEARCH',
  'ДЛСТР': 'LEN',
  'ЛЕВСИМВ': 'LEFT',
  'ПРАВСИМВ': 'RIGHT',
  'ПСТР': 'MID',
  'ПРОПИСН': 'UPPER',
  'СТРОЧН': 'LOWER',
  'ПРОПНАЧ': 'PROPER',
  'СЖПРОБЕЛЫ': 'TRIM',
  'ПЕЧСИМВ': 'CLEAN',
  'ПОВТОР': 'REPT',
  'СОВПАД': 'EXACT',
  'СИМВОЛ': 'CHAR',
  'КОДСИМВ': 'CODE',
  'ЗНАЧЕН': 'VALUE',
  'ТЕКСТ': 'TEXT',
  'РИМСКОЕ': 'ROMAN',
  'АРАБСКОЕ': 'ARABIC',
  'СЕГОДНЯ': 'TODAY',
  'ТДАТА': 'NOW',
  'ДАТА': 'DATE',
  'ГОД': 'YEAR',
  'МЕСЯЦ': 'MONTH',
  'ДЕНЬ': 'DAY',
  'ДЕНЬНЕД': 'WEEKDAY',
  'НОМНЕДЕЛИ': 'WEEKNUM',
  'ДНИ': 'DAYS',
  'РАЗНДАТ': 'DATEDIF',
  'ДАТАМЕС': 'EDATE',
  'КОНМЕСЯЦА': 'EOMONTH',
  'ЧИСТРАБДНИ': 'NETWORKDAYS',
  'РАБДЕНЬ': 'WORKDAY',
  'ДОЛЯГОДА': 'YEARFRAC',
  'ВРЕМЯ': 'TIME',
  'ЧАС': 'HOUR',
  'МИНУТЫ': 'MINUTE',
  'СЕКУНДЫ': 'SECOND',
  'ЕПУСТО': 'ISBLANK',
  'ЕЧИСЛО': 'ISNUMBER',
  'ЕТЕКСТ': 'ISTEXT',
  'ЕОШИБКА': 'ISERROR',
  'ЕНД': 'ISNA',
  'ЕЛОГИЧ': 'ISLOGICAL',
  'ЕЧЁТН': 'ISEVEN',
  'ЕНЕЧЁТ': 'ISODD',
  'ЕНЕТЕКСТ': 'ISNONTEXT',
  'ТИП': 'TYPE',
  'ПРЕОБР': 'CONVERT',
  'ДЕС.В.ДВ': 'DEC2BIN',
  'ДЕС.В.ШЕСТН': 'DEC2HEX',
  'ДЕС.В.ВОСЬМ': 'DEC2OCT',
  'ДВ.В.ДЕС': 'BIN2DEC',
  'ШЕСТН.В.ДЕС': 'HEX2DEC',
  'ВОСЬМ.В.ДЕС': 'OCT2DEC',
  'ДЕЛЬТА': 'DELTA',
  'ПОРОГ': 'GESTEP',
  'УНИК': 'UNIQUE',
  'СОРТ': 'SORT',
  'ФИЛЬТР': 'FILTER',
  'АДРЕС': 'ADDRESS',
  'ДВССЫЛ': 'INDIRECT',
  'СМЕЩ': 'OFFSET',
  'СТРОКА': 'ROW',
  'СТОЛБЕЦ': 'COLUMN',
  'ТЕКСТРАЗД': 'TEXTSPLIT',
  'МАССИВВТЕКСТ': 'ARRAYTOTEXT',
  'БИТСДВИГП': 'BITRSHIFT',
  'ДВВШЕСТН': 'BIN2HEX',
  'ШЕСТНВДВ': 'HEX2BIN',
  'ДВВВОСЬМ': 'BIN2OCT',
  'ВОСЬМВДВ': 'OCT2BIN',
  'ШЕСТНВВОСЬМ': 'HEX2OCT',
  'ВОСЬМВШЕСТН': 'OCT2HEX',
  'ФОШ': 'ERF',
  'ДОПФОШ': 'ERFC',
  'КОМПЛЕКСН': 'COMPLEX',
  'МНИМ.ВЕЩ': 'IMREAL',
  'МНИМ.ЧАСТЬ': 'IMAGINARY',
  'МНИМ.АБС': 'IMABS',
  'МНИМ.СОПРЯЖ': 'IMCONJUGATE',
  'ДВФАКТР': 'FACTDOUBLE',
  'МУЛЬТИНОМ': 'MULTINOMIAL',
  'РЯД.СУММ': 'SERIESSUM',
  'ДОЛЛДЕС': 'DOLLARDE',
  'ДОЛЛДРОБ': 'DOLLARFR',
  'СКИДКА': 'DISC',
  'ВЕЙБУЛЛ': 'WEIBULL',
  'ЭКСПРАСП': 'EXPONDIST',
  'НОРМСТОБР': 'NORMSINV',
  'ПУСТЬ': 'LET',
  'ПОСЛЕДОВ': 'SEQUENCE',
  'ВЗЯТЬ': 'TAKE',
  'УДАЛИТЬ': 'DROP',
  'ВСТЕК': 'VSTACK',
  'ГСТЕК': 'HSTACK',
  'ВСТОЛБ': 'TOCOL',
  'ВЫБОРСТОЛБ': 'CHOOSECOLS',
  'ВЫБОРСТРОК': 'CHOOSEROWS',
  'ПОИСКПОЗX': 'XMATCH',
  'ПОИСКПОЗХ': 'XMATCH',
  'МНИМ.СУММ': 'IMSUM',
  'МНИМ.РАЗН': 'IMSUB',
  'МНИМ.ПРОИЗВЕД': 'IMPRODUCT',
  'МНИМ.ДЕЛ': 'IMDIV',
  'МНИМ.СТЕПЕНЬ': 'IMPOWER',
  'МНИМ.АРГУМЕНТ': 'IMARGUMENT',
  'МНИМ.КОРЕНЬ': 'IMSQRT',
  'МНИМ.EXP': 'IMEXP',
  'МНИМ.LN': 'IMLN',
  'МНИМ.SIN': 'IMSIN',
  'МНИМ.COS': 'IMCOS',
  'БЕССЕЛЬ.J': 'BESSELJ',
  'ГАММА': 'GAMMA',
  'ГАММАНЛОГ': 'GAMMALN',
  'ФИШЕРОБР': 'FISHERINV',
  'НОРМСТРАСП': 'NORMSDIST',
  'НОРМОБР': 'NORMINV',
  'ДОВЕРИТ.НОРМ': 'CONFIDENCE.NORM',
  'ЛОГНОРМ.РАСП': 'LOGNORM.DIST',
  'ЛОГНОРМ.ОБР': 'LOGNORM.INV',
  'КОДИР.URL': 'ENCODEURL',
  'ФИКСИРОВАННЫЙ': 'FIXED',
  'РУБЛЬ': 'DOLLAR',
  'ДЛИТ': 'DURATION',
  'МДЛИТ': 'MDURATION',
  'ЦЕНАСКИДКА': 'PRICEDISC',
};

export const EXCEL_FUNCTION_CATALOG: ExcelFunctionDoc[] = [
  // === МАТЕМАТИКА И ТРИГОНОМЕТРИЯ (38) ===
  { name: 'SUM', category: 'Математика', signature: 'SUM(C2:C10)', description: 'Сумма значений в диапазоне', example: '=SUM(C2:C6)' },
  { name: 'SUMIF', category: 'Математика', signature: 'SUMIF(C2:C10, ">5")', description: 'Сумма по условию', example: '=SUMIF(C2:C6, ">5")' },
  { name: 'SUMIFS', category: 'Математика', signature: 'SUMIFS(C2:C6, B2:B6, "QA")', description: 'Сумма по нескольким условиям', example: '=SUMIFS(C2:C6, F2:F6, "В бюджете")' },
  { name: 'SUMPRODUCT', category: 'Математика', signature: 'SUMPRODUCT(C2:C6, D2:D6)', description: 'Сумма произведений соответствующих элементов массивов', example: '=SUMPRODUCT(C2:C4, D2:D4)' },
  { name: 'SUMSQ', category: 'Математика', signature: 'SUMSQ(C2:C6)', description: 'Сумма квадратов аргументов', example: '=SUMSQ(3, 4)' },
  { name: 'PRODUCT', category: 'Математика', signature: 'PRODUCT(C2:C4)', description: 'Произведение чисел', example: '=PRODUCT(C2:C4)' },
  { name: 'ROUND', category: 'Математика', signature: 'ROUND(число, 2)', description: 'Округление до N знаков', example: '=ROUND(AVERAGE(C2:C6), 1)' },
  { name: 'ROUNDUP', category: 'Математика', signature: 'ROUNDUP(число, 2)', description: 'Округление вверх от нуля', example: '=ROUNDUP(3.141, 2)' },
  { name: 'ROUNDDOWN', category: 'Математика', signature: 'ROUNDDOWN(число, 2)', description: 'Округление вниз к нулю', example: '=ROUNDDOWN(3.149, 2)' },
  { name: 'MROUND', category: 'Математика', signature: 'MROUND(число, кратность)', description: 'Округление до ближайшего кратного', example: '=MROUND(17, 5)' },
  { name: 'FLOOR', category: 'Математика', signature: 'FLOOR(число, шаг)', description: 'Округление вниз с шагом', example: '=FLOOR(C2, 5)' },
  { name: 'CEILING', category: 'Математика', signature: 'CEILING(число, шаг)', description: 'Округление вверх с шагом', example: '=CEILING(C2, 5)' },
  { name: 'INT', category: 'Математика', signature: 'INT(число)', description: 'Целая часть вниз', example: '=INT(C2)' },
  { name: 'TRUNC', category: 'Математика', signature: 'TRUNC(число, знаки)', description: 'Отбрасывает дробную часть числа', example: '=TRUNC(8.987, 1)' },
  { name: 'EVEN', category: 'Математика', signature: 'EVEN(число)', description: 'Округление до ближайшего чётного целого', example: '=EVEN(3.2)' },
  { name: 'ODD', category: 'Математика', signature: 'ODD(число)', description: 'Округление до ближайшего нечётного целого', example: '=ODD(2.1)' },
  { name: 'ABS', category: 'Математика', signature: 'ABS(число)', description: 'Модуль числа', example: '=ABS(-15)' },
  { name: 'SIGN', category: 'Математика', signature: 'SIGN(число)', description: 'Знак числа (-1, 0 или 1)', example: '=SIGN(E4)' },
  { name: 'SQRT', category: 'Математика', signature: 'SQRT(число)', description: 'Квадратный корень', example: '=SQRT(C2)' },
  { name: 'SQRTPI', category: 'Математика', signature: 'SQRTPI(число)', description: 'Квадратный корень из (число × π)', example: '=SQRTPI(2)' },
  { name: 'POWER', category: 'Математика', signature: 'POWER(база, степень)', description: 'Возведение в степень', example: '=POWER(2, 10)' },
  { name: 'EXP', category: 'Математика', signature: 'EXP(число)', description: 'Экспонента e^x', example: '=EXP(1)' },
  { name: 'LN', category: 'Математика', signature: 'LN(число)', description: 'Натуральный логарифм', example: '=LN(10)' },
  { name: 'LOG', category: 'Математика', signature: 'LOG(число, основание)', description: 'Логарифм по заданному основанию', example: '=LOG(64, 2)' },
  { name: 'LOG10', category: 'Математика', signature: 'LOG10(число)', description: 'Десятичный логарифм', example: '=LOG10(1000)' },
  { name: 'MOD', category: 'Математика', signature: 'MOD(число, делитель)', description: 'Остаток от деления', example: '=MOD(17, 5)' },
  { name: 'QUOTIENT', category: 'Математика', signature: 'QUOTIENT(числитель, знаменатель)', description: 'Целая часть от деления', example: '=QUOTIENT(17, 5)' },
  { name: 'FACT', category: 'Математика', signature: 'FACT(n)', description: 'Факториал числа n!', example: '=FACT(5)' },
  { name: 'COMBIN', category: 'Математика', signature: 'COMBIN(n, k)', description: 'Число сочетаний C(n, k)', example: '=COMBIN(8, 2)' },
  { name: 'PERMUT', category: 'Математика', signature: 'PERMUT(n, k)', description: 'Число размещений P(n, k)', example: '=PERMUT(5, 3)' },
  { name: 'GCD', category: 'Математика', signature: 'GCD(a, b)', description: 'Наибольший общий делитель (НОД)', example: '=GCD(24, 36)' },
  { name: 'LCM', category: 'Математика', signature: 'LCM(a, b)', description: 'Наименьшее общее кратное (НОК)', example: '=LCM(12, 18)' },
  { name: 'PI', category: 'Математика', signature: 'PI()', description: 'Число π (3.14159265...)', example: '=ROUND(PI(), 4)' },
  { name: 'SIN', category: 'Математика', signature: 'SIN(радианы)', description: 'Синус угла в радианах', example: '=ROUND(SIN(RADIANS(30)), 2)' },
  { name: 'COS', category: 'Математика', signature: 'COS(радианы)', description: 'Косинус угла в радианах', example: '=ROUND(COS(RADIANS(60)), 2)' },
  { name: 'TAN', category: 'Математика', signature: 'TAN(радианы)', description: 'Тангенс угла в радианах', example: '=ROUND(TAN(RADIANS(45)), 2)' },
  { name: 'ASIN', category: 'Математика', signature: 'ASIN(число)', description: 'Арксинус в радианах', example: '=ROUND(DEGREES(ASIN(0.5)), 1)' },
  { name: 'ACOS', category: 'Математика', signature: 'ACOS(число)', description: 'Арккосинус в радианах', example: '=ROUND(DEGREES(ACOS(0.5)), 1)' },
  { name: 'ATAN', category: 'Математика', signature: 'ATAN(число)', description: 'Арктангенс в радианах', example: '=ROUND(DEGREES(ATAN(1)), 1)' },
  { name: 'ATAN2', category: 'Математика', signature: 'ATAN2(x, y)', description: 'Арктангенс по координатам (x, y)', example: '=ROUND(DEGREES(ATAN2(1, 1)), 1)' },
  { name: 'SINH', category: 'Математика', signature: 'SINH(число)', description: 'Гиперболический синус', example: '=ROUND(SINH(1), 3)' },
  { name: 'COSH', category: 'Математика', signature: 'COSH(число)', description: 'Гиперболический косинус', example: '=ROUND(COSH(1), 3)' },
  { name: 'TANH', category: 'Математика', signature: 'TANH(число)', description: 'Гиперболический тангенс', example: '=ROUND(TANH(1), 3)' },
  { name: 'RADIANS', category: 'Математика', signature: 'RADIANS(градусы)', description: 'Перевод градусов в радианы', example: '=ROUND(RADIANS(180), 4)' },
  { name: 'DEGREES', category: 'Математика', signature: 'DEGREES(радианы)', description: 'Перевод радиан в градусы', example: '=ROUND(DEGREES(PI()), 0)' },
  { name: 'RAND', category: 'Математика', signature: 'RAND()', description: 'Случайное число от 0 до 1', example: '=ROUND(RAND(), 3)' },
  { name: 'RANDBETWEEN', category: 'Математика', signature: 'RANDBETWEEN(min, max)', description: 'Случайное целое в диапазоне', example: '=RANDBETWEEN(1, 100)' },

  // === СТАТИСТИКА И АНАЛИТИКА (29) ===
  { name: 'AVERAGE', category: 'Статистика', signature: 'AVERAGE(C2:C10)', description: 'Среднее арифметическое', example: '=AVERAGE(C2:C6)' },
  { name: 'AVERAGEIF', category: 'Статистика', signature: 'AVERAGEIF(C2:C10, ">5")', description: 'Среднее по условию', example: '=AVERAGEIF(C2:C6, ">20000")' },
  { name: 'AVERAGEIFS', category: 'Статистика', signature: 'AVERAGEIFS(C2:C6, F2:F6, "В бюджете")', description: 'Среднее по нескольким условиям', example: '=AVERAGEIFS(C2:C6, F2:F6, "В бюджете")' },
  { name: 'MEDIAN', category: 'Статистика', signature: 'MEDIAN(C2:C10)', description: 'Медиана выборки', example: '=MEDIAN(C2:C6)' },
  { name: 'MODE', category: 'Статистика', signature: 'MODE(C2:C10)', description: 'Наиболее часто встречающееся значение', example: '=MODE(C2:C6)' },
  { name: 'MIN', category: 'Статистика', signature: 'MIN(C2:C10)', description: 'Минимальное значение', example: '=MIN(C2:C6)' },
  { name: 'MAX', category: 'Статистика', signature: 'MAX(C2:C10)', description: 'Максимальное значение', example: '=MAX(C2:C6)' },
  { name: 'MINIFS', category: 'Статистика', signature: 'MINIFS(C2:C6, F2:F6, "В бюджете")', description: 'Минимум по нескольким условиям', example: '=MINIFS(C2:C6, F2:F6, "В бюджете")' },
  { name: 'MAXIFS', category: 'Статистика', signature: 'MAXIFS(C2:C6, F2:F6, "В бюджете")', description: 'Максимум по нескольким условиям', example: '=MAXIFS(C2:C6, F2:F6, "В бюджете")' },
  { name: 'COUNT', category: 'Статистика', signature: 'COUNT(C2:C10)', description: 'Количество чисел', example: '=COUNT(C2:C6)' },
  { name: 'COUNTA', category: 'Статистика', signature: 'COUNTA(A2:A10)', description: 'Количество непустых ячеек', example: '=COUNTA(A2:A6)' },
  { name: 'COUNTBLANK', category: 'Статистика', signature: 'COUNTBLANK(A1:D10)', description: 'Количество пустых ячеек в диапазоне', example: '=COUNTBLANK(A1:F10)' },
  { name: 'COUNTIF', category: 'Статистика', signature: 'COUNTIF(C2:C10, ">5")', description: 'Количество по условию', example: '=COUNTIF(C2:C6, ">25000")' },
  { name: 'COUNTIFS', category: 'Статистика', signature: 'COUNTIFS(B2:B6, "QA", C2:C6, ">1000")', description: 'Количество по нескольким условиям', example: '=COUNTIFS(B2:B6, "Инженерия", C2:C6, ">50000")' },
  { name: 'STDEV', category: 'Статистика', signature: 'STDEV(C2:C10)', description: 'Стандартное отклонение по выборке', example: '=ROUND(STDEV(C2:C6), 2)' },
  { name: 'STDEVP', category: 'Статистика', signature: 'STDEVP(C2:C10)', description: 'Стандартное отклонение генеральной совокупности', example: '=ROUND(STDEVP(C2:C6), 2)' },
  { name: 'VAR', category: 'Статистика', signature: 'VAR(C2:C10)', description: 'Дисперсия выборки', example: '=ROUND(VAR(C2:C6), 2)' },
  { name: 'VARP', category: 'Статистика', signature: 'VARP(C2:C10)', description: 'Дисперсия генеральной совокупности', example: '=ROUND(VARP(C2:C6), 2)' },
  { name: 'GEOMEAN', category: 'Статистика', signature: 'GEOMEAN(C2:C6)', description: 'Среднее геометрическое', example: '=ROUND(GEOMEAN(C2:C6), 2)' },
  { name: 'HARMEAN', category: 'Статистика', signature: 'HARMEAN(C2:C6)', description: 'Среднее гармоническое', example: '=ROUND(HARMEAN(C2:C6), 2)' },
  { name: 'AVEDEV', category: 'Статистика', signature: 'AVEDEV(C2:C6)', description: 'Среднее абсолютное отклонение', example: '=ROUND(AVEDEV(C2:C6), 2)' },
  { name: 'RANK', category: 'Статистика', signature: 'RANK(C2, C2:C6)', description: 'Ранг числа в диапазоне', example: '=RANK(C2, C2:C6)' },
  { name: 'LARGE', category: 'Статистика', signature: 'LARGE(C2:C6, 2)', description: 'K-е наибольшее значение', example: '=LARGE(C2:C6, 2)' },
  { name: 'SMALL', category: 'Статистика', signature: 'SMALL(C2:C6, 2)', description: 'K-е наименьшее значение', example: '=SMALL(C2:C6, 2)' },
  { name: 'PERCENTILE', category: 'Статистика', signature: 'PERCENTILE(C2:C6, 0.75)', description: 'Перцентиль выборки (k от 0 до 1)', example: '=PERCENTILE(C2:C6, 0.75)' },
  { name: 'QUARTILE', category: 'Статистика', signature: 'QUARTILE(C2:C6, 3)', description: 'Квартиль выборки (0..4)', example: '=QUARTILE(C2:C6, 3)' },
  { name: 'CORREL', category: 'Статистика', signature: 'CORREL(C2:C6, D2:D6)', description: 'Коэффициент корреляции Пирсона', example: '=ROUND(CORREL(C2:C6, D2:D6), 4)' },
  { name: 'SLOPE', category: 'Статистика', signature: 'SLOPE(D2:D6, C2:C6)', description: 'Наклон линии линейной регрессии', example: '=ROUND(SLOPE(D2:D6, C2:C6), 4)' },
  { name: 'INTERCEPT', category: 'Статистика', signature: 'INTERCEPT(D2:D6, C2:C6)', description: 'Отрезок пересечения линейной регрессии', example: '=ROUND(INTERCEPT(D2:D6, C2:C6), 2)' },
  { name: 'FORECAST', category: 'Статистика', signature: 'FORECAST(x, Y_range, X_range)', description: 'Линейный прогноз значения Y для заданного X', example: '=ROUND(FORECAST(50000, D2:D6, C2:C6), 2)' },

  // === ФИНАНСЫ (13) ===
  { name: 'PMT', category: 'Финансы', signature: 'PMT(ставка, периоды, сумма)', description: 'Аннуитетный платёж по кредиту', example: '=ROUND(PMT(0.12/12, 12, -100000), 2)' },
  { name: 'FV', category: 'Финансы', signature: 'FV(ставка, периоды, взнос[, pv])', description: 'Будущая стоимость инвестиций', example: '=ROUND(FV(0.08/12, 12, -10000), 2)' },
  { name: 'PV', category: 'Финансы', signature: 'PV(ставка, периоды, платёж[, fv])', description: 'Текущая приведённая стоимость (PV)', example: '=ROUND(PV(0.1/12, 24, -5000), 2)' },
  { name: 'NPV', category: 'Финансы', signature: 'NPV(ставка, C2:C6)', description: 'Чистая приведённая стоимость (NPV)', example: '=ROUND(NPV(0.1, C2:C6), 2)' },
  { name: 'IRR', category: 'Финансы', signature: 'IRR(C2:C6)', description: 'Внутренняя норма доходности (IRR)', example: '=ROUND(IRR(C2:C6), 4)' },
  { name: 'NPER', category: 'Финансы', signature: 'NPER(ставка, платёж, сумма)', description: 'Количество периодов выплаты', example: '=ROUND(NPER(0.12/12, -10000, 100000), 1)' },
  { name: 'RATE', category: 'Финансы', signature: 'RATE(периоды, платёж, сумма)', description: 'Процентная ставка за период', example: '=ROUND(RATE(12, -8885, 100000)*12, 4)' },
  { name: 'IPMT', category: 'Финансы', signature: 'IPMT(ставка, период, всего, сумма)', description: 'Процентная часть платежа за период', example: '=ROUND(IPMT(0.12/12, 1, 12, -100000), 2)' },
  { name: 'PPMT', category: 'Финансы', signature: 'PPMT(ставка, период, всего, сумма)', description: 'Основной долг в платеже за период', example: '=ROUND(PPMT(0.12/12, 1, 12, -100000), 2)' },
  { name: 'SLN', category: 'Финансы', signature: 'SLN(стоимость, остаток, срок)', description: 'Линейная амортизация актива за период', example: '=SLN(100000, 10000, 5)' },
  { name: 'DB', category: 'Финансы', signature: 'DB(стоимость, остаток, срок, период)', description: 'Амортизация методом фиксированного остатка', example: '=ROUND(DB(100000, 10000, 5, 1), 2)' },
  { name: 'EFFECT', category: 'Финансы', signature: 'EFFECT(номинал, периодов_в_год)', description: 'Эффективная годовая процентная ставка', example: '=ROUND(EFFECT(0.12, 12), 4)' },
  { name: 'NOMINAL', category: 'Финансы', signature: 'NOMINAL(эффективн, периодов_в_год)', description: 'Номинальная годовая процентная ставка', example: '=ROUND(NOMINAL(0.1268, 12), 4)' },

  // === ПОИСК И ССЫЛКИ (8) ===
  { name: 'VLOOKUP', category: 'Поиск и ссылки', signature: 'VLOOKUP(ключ, A2:D10, 3)', description: 'Вертикальный поиск по 1-му столбцу', example: '=VLOOKUP(A2, A2:D6, 3)' },
  { name: 'HLOOKUP', category: 'Поиск и ссылки', signature: 'HLOOKUP(ключ, A1:F6, 2)', description: 'Горизонтальный поиск по 1-й строке', example: '=HLOOKUP("План (₽)", A1:F6, 2)' },
  { name: 'XLOOKUP', category: 'Поиск и ссылки', signature: 'XLOOKUP(ключ, A2:A6, D2:D6, "Нет")', description: 'Современный поиск по любому столбцу', example: '=XLOOKUP("Дизайн и шрифты", A2:A6, D2:D6, "Не найдено")' },
  { name: 'INDEX', category: 'Поиск и ссылки', signature: 'INDEX(A2:D6, 2, 3)', description: 'Значение ячейки по строке и столбцу', example: '=INDEX(A2:D6, 2, 3)' },
  { name: 'MATCH', category: 'Поиск и ссылки', signature: 'MATCH("QA", B2:B6, 0)', description: 'Позиция элемента в диапазоне', example: '=MATCH("QA", B2:B6, 0)' },
  { name: 'CHOOSE', category: 'Поиск и ссылки', signature: 'CHOOSE(индекс, вал1, вал2, ...)', description: 'Выбор значения по порядковому номеру', example: '=CHOOSE(2, "Низкий", "Средний", "Высокий")' },
  { name: 'ROWS', category: 'Поиск и ссылки', signature: 'ROWS(A2:D6)', description: 'Количество строк в диапазоне', example: '=ROWS(A2:D6)' },
  { name: 'COLUMNS', category: 'Поиск и ссылки', signature: 'COLUMNS(A2:F6)', description: 'Количество столбцов в диапазоне', example: '=COLUMNS(A2:F6)' },

  // === ЛОГИКА (9) ===
  { name: 'IF', category: 'Логика', signature: 'IF(C7>20, "Да", "Нет")', description: 'Условный оператор', example: '=IF(C7>20, "Высокий", "Норма")' },
  { name: 'IFS', category: 'Логика', signature: 'IFS(усл1, знач1, усл2, знач2)', description: 'Множественное ветвление без вложенных IF', example: '=IFS(C2>100000, "Крупный", C2>30000, "Средний", TRUE, "Малый")' },
  { name: 'SWITCH', category: 'Логика', signature: 'SWITCH(знач, кейс1, рез1, ..., дефолт)', description: 'Выбор результата по точному совпадению', example: '=SWITCH(B2, "QA", "Тесты", "UX", "Дизайн", "Прочее")' },
  { name: 'AND', category: 'Логика', signature: 'AND(C2>1000, E2>=0)', description: 'Логическое И (TRUE/FALSE)', example: '=AND(C2>1000, E2>=0)' },
  { name: 'OR', category: 'Логика', signature: 'OR(E2<0, C2>100000)', description: 'Логическое ИЛИ (TRUE/FALSE)', example: '=OR(E2<0, C2>100000)' },
  { name: 'XOR', category: 'Логика', signature: 'XOR(C2>1000, E2<0)', description: 'Исключающее ИЛИ (ровно одно TRUE)', example: '=XOR(C2>1000, E2<0)' },
  { name: 'NOT', category: 'Логика', signature: 'NOT(E2<0)', description: 'Логическое НЕ', example: '=NOT(E2<0)' },
  { name: 'IFERROR', category: 'Логика', signature: 'IFERROR(выражение, "0")', description: 'Значение при любой ошибке формулы', example: '=IFERROR(C2/0, 0)' },
  { name: 'IFNA', category: 'Логика', signature: 'IFNA(выражение, "Нет данных")', description: 'Значение при ошибке #N/A', example: '=IFNA(VLOOKUP("Нет", A2:C6, 2), "Не найдено")' },

  // === ТЕКСТ (21) ===
  { name: 'CONCAT', category: 'Текст', signature: 'CONCAT(A2, " - ", B2)', description: 'Объединение строк', example: '=CONCAT(A2, " (", C2, ")")' },
  { name: 'CONCATENATE', category: 'Текст', signature: 'CONCATENATE(A2, " ", B2)', description: 'Сцепление текстовых строк (совместимость Excel)', example: '=CONCATENATE(A2, ": ", C2)' },
  { name: 'TEXTJOIN', category: 'Текст', signature: 'TEXTJOIN(", ", TRUE, A2:A5)', description: 'Склейка диапазона через разделитель', example: '=TEXTJOIN(", ", TRUE, A2:A5)' },
  { name: 'SUBSTITUTE', category: 'Текст', signature: 'SUBSTITUTE(A2, "старое", "новое")', description: 'Замена подстроки в тексте', example: '=SUBSTITUTE(A3, "Rust", "Rust v2")' },
  { name: 'REPLACE', category: 'Текст', signature: 'REPLACE(текст, старт, длина, новый)', description: 'Замена части строки по позиции и длине', example: '=REPLACE("OmniOffice", 1, 4, "Super")' },
  { name: 'FIND', category: 'Текст', signature: 'FIND("Rust", A3)', description: 'Позиция подстроки (с учётом регистра)', example: '=FIND("Rust", A3)' },
  { name: 'SEARCH', category: 'Текст', signature: 'SEARCH("rust", A3)', description: 'Позиция подстроки (без учёта регистра)', example: '=SEARCH("rust", A3)' },
  { name: 'LEN', category: 'Текст', signature: 'LEN(A2)', description: 'Длина текста в символах', example: '=LEN(A2)' },
  { name: 'LEFT', category: 'Текст', signature: 'LEFT(A2, 5)', description: 'Первые N символов текста', example: '=LEFT(A2, 6)' },
  { name: 'RIGHT', category: 'Текст', signature: 'RIGHT(A2, 4)', description: 'Последние N символов текста', example: '=RIGHT(A2, 4)' },
  { name: 'MID', category: 'Текст', signature: 'MID(A2, 2, 4)', description: 'Подстрока с позиции', example: '=MID(A2, 1, 5)' },
  { name: 'UPPER', category: 'Текст', signature: 'UPPER(A2)', description: 'В ВЕРХНИЙ РЕГИСТР', example: '=UPPER(A2)' },
  { name: 'LOWER', category: 'Текст', signature: 'LOWER(A2)', description: 'в нижний регистр', example: '=LOWER(A2)' },
  { name: 'PROPER', category: 'Текст', signature: 'PROPER(A2)', description: 'Каждое Слово С Заглавной', example: '=PROPER(A2)' },
  { name: 'TRIM', category: 'Текст', signature: 'TRIM(A2)', description: 'Удалить лишние пробелы', example: '=TRIM(A2)' },
  { name: 'CLEAN', category: 'Текст', signature: 'CLEAN(A2)', description: 'Удалить непечатаемые символы', example: '=CLEAN(A2)' },
  { name: 'REPT', category: 'Текст', signature: 'REPT("★", 5)', description: 'Повторение текста N раз', example: '=REPT("★", 5)' },
  { name: 'EXACT', category: 'Текст', signature: 'EXACT(текст1, текст2)', description: 'Точное совпадение строк с учётом регистра', example: '=EXACT("QA", B4)' },
  { name: 'CHAR', category: 'Текст', signature: 'CHAR(65)', description: 'Символ по коду Unicode/ASCII', example: '=CHAR(65)' },
  { name: 'CODE', category: 'Текст', signature: 'CODE("A")', description: 'Числовой код первого символа текста', example: '=CODE("A")' },
  { name: 'VALUE', category: 'Текст', signature: 'VALUE("1250.5")', description: 'Преобразование текста в число', example: '=VALUE("1250.5")' },
  { name: 'TEXT', category: 'Текст', signature: 'TEXT(C2, "0.00")', description: 'Форматирование числа в текст (0.00, 0%, #,##0)', example: '=TEXT(0.245, "0.0%")' },

  // === ДАТА И ВРЕМЯ (13) ===
  { name: 'TODAY', category: 'Дата и время', signature: 'TODAY()', description: 'Текущая дата', example: '=TODAY()' },
  { name: 'NOW', category: 'Дата и время', signature: 'NOW()', description: 'Текущие дата и время', example: '=NOW()' },
  { name: 'DATE', category: 'Дата и время', signature: 'DATE(2026, 12, 28)', description: 'Создание даты по году, месяцу и дню', example: '=DATE(2026, 12, 31)' },
  { name: 'YEAR', category: 'Дата и время', signature: 'YEAR("2026-12-28")', description: 'Извлечение года из даты', example: '=YEAR(TODAY())' },
  { name: 'MONTH', category: 'Дата и время', signature: 'MONTH("2026-12-28")', description: 'Номер месяца (1–12)', example: '=MONTH(TODAY())' },
  { name: 'DAY', category: 'Дата и время', signature: 'DAY("2026-12-28")', description: 'День месяца (1–31)', example: '=DAY(TODAY())' },
  { name: 'WEEKDAY', category: 'Дата и время', signature: 'WEEKDAY(дата[, тип])', description: 'День недели (тип 2: Пн=1..Вс=7)', example: '=WEEKDAY(TODAY(), 2)' },
  { name: 'WEEKNUM', category: 'Дата и время', signature: 'WEEKNUM(дата)', description: 'Номер недели в году', example: '=WEEKNUM(TODAY())' },
  { name: 'DAYS', category: 'Дата и время', signature: 'DAYS(конец, начало)', description: 'Разница в днях между датами', example: '=DAYS("2026-12-31", "2026-01-01")' },
  { name: 'DATEDIF', category: 'Дата и время', signature: 'DATEDIF(начало, конец, "D"|"M"|"Y")', description: 'Разница между датами в днях, месяцах или годах', example: '=DATEDIF("2025-01-01", "2026-12-28", "M")' },
  { name: 'EDATE', category: 'Дата и время', signature: 'EDATE(дата, месяцы)', description: 'Сдвиг даты на указанное число месяцев', example: '=EDATE("2026-01-15", 3)' },
  { name: 'EOMONTH', category: 'Дата и время', signature: 'EOMONTH(дата, месяцы)', description: 'Последний день месяца со сдвигом', example: '=EOMONTH("2026-02-10", 0)' },
  { name: 'NETWORKDAYS', category: 'Дата и время', signature: 'NETWORKDAYS(начало, конец)', description: 'Количество рабочих дней (Пн–Пт) между датами', example: '=NETWORKDAYS("2026-12-01", "2026-12-31")' },

  // === ИНФОРМАЦИЯ И ПРОВЕРКА (8) ===
  { name: 'ISBLANK', category: 'Информация', signature: 'ISBLANK(A9)', description: 'TRUE, если ячейка пуста', example: '=ISBLANK(A9)' },
  { name: 'ISNUMBER', category: 'Информация', signature: 'ISNUMBER(C2)', description: 'TRUE, если значение является числом', example: '=ISNUMBER(C2)' },
  { name: 'ISTEXT', category: 'Информация', signature: 'ISTEXT(A2)', description: 'TRUE, если значение является текстом', example: '=ISTEXT(A2)' },
  { name: 'ISERROR', category: 'Информация', signature: 'ISERROR(C2/0)', description: 'TRUE при любой ошибке формулы', example: '=ISERROR(C2/0)' },
  { name: 'ISNA', category: 'Информация', signature: 'ISNA(выражение)', description: 'TRUE, если результат равен #N/A', example: '=ISNA(VLOOKUP("X", A2:B6, 2))' },
  { name: 'ISLOGICAL', category: 'Информация', signature: 'ISLOGICAL(TRUE)', description: 'TRUE, если значение логическое', example: '=ISLOGICAL(AND(1=1, 2=2))' },
  { name: 'ISEVEN', category: 'Информация', signature: 'ISEVEN(число)', description: 'TRUE, если число чётное', example: '=ISEVEN(42)' },
  { name: 'ISODD', category: 'Информация', signature: 'ISODD(число)', description: 'TRUE, если число нечётное', example: '=ISODD(43)' },
  { name: 'ISNONTEXT', category: 'Информация', signature: 'ISNONTEXT(C2)', description: 'TRUE, если значение не является текстом', example: '=ISNONTEXT(C2)' },
  { name: 'N', category: 'Информация', signature: 'N(значение)', description: 'Преобразование значения в число (TRUE=1, текст=0)', example: '=N(C2)' },
  { name: 'T', category: 'Информация', signature: 'T(значение)', description: 'Возвращает текст, если аргумент строка, иначе пусто', example: '=T(A2)' },
  { name: 'TYPE', category: 'Информация', signature: 'TYPE(значение)', description: 'Код типа значения (1=число, 2=текст, 4=логика, 16=ошибка)', example: '=TYPE(C2)' },

  // === РАСШИРЕННЫЕ ФИНАНСЫ (+10) ===
  { name: 'SYD', category: 'Финансы', signature: 'SYD(стоимость, остаток, срок, период)', description: 'Амортизация по сумме чисел лет', example: '=ROUND(SYD(100000, 10000, 5, 1), 2)' },
  { name: 'DDB', category: 'Финансы', signature: 'DDB(стоимость, остаток, срок, период[, коэф])', description: 'Двойная ускоренная амортизация', example: '=ROUND(DDB(100000, 10000, 5, 1), 2)' },
  { name: 'MIRR', category: 'Финансы', signature: 'MIRR(C2:C6, ставка_фин, ставка_реинв)', description: 'Модифицированная внутренняя норма доходности (MIRR)', example: '=ROUND(MIRR(C2:C6, 0.1, 0.12), 4)' },
  { name: 'XNPV', category: 'Финансы', signature: 'XNPV(ставка, потоки, даты)', description: 'Чистая приведённая стоимость для нерегулярных дат', example: '=ROUND(XNPV(0.1, B2:B5, A2:A5), 2)' },
  { name: 'XIRR', category: 'Финансы', signature: 'XIRR(потоки, даты)', description: 'Внутренняя норма доходности для нерегулярных дат', example: '=ROUND(XIRR(B2:B5, A2:A5), 4)' },
  { name: 'CUMIPMT', category: 'Финансы', signature: 'CUMIPMT(ставка, nper, pv, старт, конец)', description: 'Накопленные проценты по кредиту за период', example: '=ROUND(CUMIPMT(0.12/12, 12, 100000, 1, 6), 2)' },
  { name: 'CUMPRINC', category: 'Финансы', signature: 'CUMPRINC(ставка, nper, pv, старт, конец)', description: 'Накопленный основной долг за период', example: '=ROUND(CUMPRINC(0.12/12, 12, 100000, 1, 6), 2)' },
  { name: 'FVSCHEDULE', category: 'Финансы', signature: 'FVSCHEDULE(сумма, ставки)', description: 'Будущая стоимость с переменной ставкой', example: '=ROUND(FVSCHEDULE(100000, 0.08, 0.1, 0.12), 2)' },
  { name: 'PDURATION', category: 'Финансы', signature: 'PDURATION(ставка, pv, fv)', description: 'Число периодов роста инвестиции до цели', example: '=ROUND(PDURATION(0.1, 100000, 200000), 2)' },
  { name: 'RRI', category: 'Финансы', signature: 'RRI(периоды, pv, fv)', description: 'Эквивалентная ставка роста (CAGR)', example: '=ROUND(RRI(3, 100000, 150000), 4)' },

  // === РАСШИРЕННАЯ СТАТИСТИКА (+15) ===
  { name: 'TRIMMEAN', category: 'Статистика', signature: 'TRIMMEAN(C2:C10, доля)', description: 'Усечённое среднее без крайних выбросов', example: '=ROUND(TRIMMEAN(C2:C6, 0.2), 2)' },
  { name: 'PERCENTRANK', category: 'Статистика', signature: 'PERCENTRANK(C2:C10, значение)', description: 'Относительный перцентильный ранг значения (0..1)', example: '=ROUND(PERCENTRANK(C2:C6, C2), 3)' },
  { name: 'DEVSQ', category: 'Статистика', signature: 'DEVSQ(C2:C10)', description: 'Сумма квадратов отклонений от среднего', example: '=ROUND(DEVSQ(C2:C6), 2)' },
  { name: 'COVAR', category: 'Статистика', signature: 'COVAR(C2:C6, D2:D6)', description: 'Ковариация двух рядов данных', example: '=ROUND(COVAR(C2:C6, D2:D6), 2)' },
  { name: 'RSQ', category: 'Статистика', signature: 'RSQ(D2:D6, C2:C6)', description: 'Коэффициент детерминации R² регрессии', example: '=ROUND(RSQ(D2:D6, C2:C6), 4)' },
  { name: 'STEYX', category: 'Статистика', signature: 'STEYX(D2:D6, C2:C6)', description: 'Стандартная ошибка предсказания Y по X', example: '=ROUND(STEYX(D2:D6, C2:C6), 2)' },
  { name: 'STANDARDIZE', category: 'Статистика', signature: 'STANDARDIZE(x, среднее, ст_откл)', description: 'Нормализованное Z-значение', example: '=ROUND(STANDARDIZE(85, 70, 10), 2)' },
  { name: 'CONFIDENCE', category: 'Статистика', signature: 'CONFIDENCE(alpha, sigma, n)', description: 'Доверительный интервал нормального распределения', example: '=ROUND(CONFIDENCE(0.05, 2.5, 50), 3)' },
  { name: 'POISSON', category: 'Статистика', signature: 'POISSON(x, среднее, накоп)', description: 'Распределение Пуассона', example: '=ROUND(POISSON(3, 2, FALSE), 4)' },
  { name: 'BINOMDIST', category: 'Статистика', signature: 'BINOMDIST(k, n, p, накоп)', description: 'Биномиальное распределение вероятностей', example: '=ROUND(BINOMDIST(2, 10, 0.2, FALSE), 4)' },
  { name: 'NORMDIST', category: 'Статистика', signature: 'NORMDIST(x, mean, sd, накоп)', description: 'Нормальное распределение (плотность или CDF)', example: '=ROUND(NORMDIST(1.96, 0, 1, TRUE), 4)' },
  { name: 'FISHER', category: 'Статистика', signature: 'FISHER(r)', description: 'Преобразование Фишера для корреляции', example: '=ROUND(FISHER(0.75), 4)' },
  { name: 'SKEW', category: 'Статистика', signature: 'SKEW(C2:C10)', description: 'Коэффициент асимметрии распределения', example: '=ROUND(SKEW(C2:C6), 3)' },
  { name: 'KURT', category: 'Статистика', signature: 'KURT(C2:C10)', description: 'Эксцесс (островершинность) распределения', example: '=ROUND(KURT(C2:C6), 3)' },
  { name: 'SUMXMY2', category: 'Статистика', signature: 'SUMXMY2(C2:C6, D2:D6)', description: 'Сумма квадратов разностей массивов Σ(x-y)²', example: '=SUMXMY2(C2:C6, D2:D6)' },

  // === СОВРЕМЕННЫЙ ТЕКСТ EXCEL 365 (+10) ===
  { name: 'TEXTBEFORE', category: 'Текст', signature: 'TEXTBEFORE(текст, разделитель)', description: 'Извлечь текст до указанного разделителя', example: '=TEXTBEFORE("user@omnioffice.ru", "@")' },
  { name: 'TEXTAFTER', category: 'Текст', signature: 'TEXTAFTER(текст, разделитель)', description: 'Извлечь текст после указанного разделителя', example: '=TEXTAFTER("user@omnioffice.ru", "@")' },
  { name: 'ROMAN', category: 'Текст', signature: 'ROMAN(число)', description: 'Преобразование числа в римскую запись (1..3999)', example: '=ROMAN(2026)' },
  { name: 'ARABIC', category: 'Текст', signature: 'ARABIC("MMXXVI")', description: 'Преобразование римского числа в арабское', example: '=ARABIC("MMXXVI")' },
  { name: 'NUMBERVALUE', category: 'Текст', signature: 'NUMBERVALUE("1 250,50", ",", " ")', description: 'Разбор числа из локализованной строки', example: '=NUMBERVALUE("1 250,50", ",", " ")' },
  { name: 'UNICHAR', category: 'Текст', signature: 'UNICHAR(9733)', description: 'Символ Unicode по десятичному коду', example: '=UNICHAR(9733)' },
  { name: 'UNICODE', category: 'Текст', signature: 'UNICODE("★")', description: 'Код Unicode первого символа строки', example: '=UNICODE("★")' },
  { name: 'BASE', category: 'Текст', signature: 'BASE(число, основание[, мин_длина])', description: 'Перевод числа в систему счисления 2..36', example: '=BASE(255, 16, 4)' },
  { name: 'DECIMAL', category: 'Текст', signature: 'DECIMAL("FF", 16)', description: 'Перевод числа из системы 2..36 в десятичную', example: '=DECIMAL("FF", 16)' },
  { name: 'VALUETOTEXT', category: 'Текст', signature: 'VALUETOTEXT(значение)', description: 'Преобразование любого значения в текст', example: '=VALUETOTEXT(C2)' },

  // === РАСШИРЕННЫЕ ДАТА И ВРЕМЯ (+7) ===
  { name: 'WORKDAY', category: 'Дата и время', signature: 'WORKDAY(дата, раб_дни)', description: 'Дата через N рабочих дней (без Сб/Вс)', example: '=WORKDAY("2026-12-01", 10)' },
  { name: 'ISOWEEKNUM', category: 'Дата и время', signature: 'ISOWEEKNUM(дата)', description: 'Номер недели по стандарту ISO-8601', example: '=ISOWEEKNUM("2026-12-28")' },
  { name: 'YEARFRAC', category: 'Дата и время', signature: 'YEARFRAC(начало, конец)', description: 'Доля года между двумя датами', example: '=ROUND(YEARFRAC("2026-01-01", "2026-07-01"), 3)' },
  { name: 'TIME', category: 'Дата и время', signature: 'TIME(часы, минуты, секунды)', description: 'Форматирование времени ЧЧ:ММ:СС', example: '=TIME(14, 30, 0)' },
  { name: 'HOUR', category: 'Дата и время', signature: 'HOUR("14:35:20")', description: 'Извлечь часы из строки времени (0–23)', example: '=HOUR("14:35:20")' },
  { name: 'MINUTE', category: 'Дата и время', signature: 'MINUTE("14:35:20")', description: 'Извлечь минуты из строки времени (0–59)', example: '=MINUTE("14:35:20")' },
  { name: 'SECOND', category: 'Дата и время', signature: 'SECOND("14:35:20")', description: 'Извлечь секунды из строки времени (0–59)', example: '=SECOND("14:35:20")' },

  // === ИНЖЕНЕРНЫЕ И СИСТЕМЫ СЧИСЛЕНИЯ (13) ===
  { name: 'DEC2BIN', category: 'Инженерные', signature: 'DEC2BIN(число)', description: 'Из десятичной в двоичную систему', example: '=DEC2BIN(42)' },
  { name: 'DEC2HEX', category: 'Инженерные', signature: 'DEC2HEX(число)', description: 'Из десятичной в шестнадцатеричную', example: '=DEC2HEX(255)' },
  { name: 'DEC2OCT', category: 'Инженерные', signature: 'DEC2OCT(число)', description: 'Из десятичной в восьмеричную', example: '=DEC2OCT(64)' },
  { name: 'BIN2DEC', category: 'Инженерные', signature: 'BIN2DEC("101010")', description: 'Из двоичной в десятичную систему', example: '=BIN2DEC("101010")' },
  { name: 'HEX2DEC', category: 'Инженерные', signature: 'HEX2DEC("FF")', description: 'Из шестнадцатеричной в десятичную', example: '=HEX2DEC("FF")' },
  { name: 'OCT2DEC', category: 'Инженерные', signature: 'OCT2DEC("100")', description: 'Из восьмеричной в десятичную', example: '=OCT2DEC("100")' },
  { name: 'CONVERT', category: 'Инженерные', signature: 'CONVERT(число, "km", "mi")', description: 'Конвертер единиц (km/m/mi/ft, kg/lb/g, C/F/K, h/min/s)', example: '=ROUND(CONVERT(100, "km", "mi"), 2)' },
  { name: 'BITAND', category: 'Инженерные', signature: 'BITAND(a, b)', description: 'Побитовое И двух целых чисел', example: '=BITAND(13, 10)' },
  { name: 'BITOR', category: 'Инженерные', signature: 'BITOR(a, b)', description: 'Побитовое ИЛИ двух целых чисел', example: '=BITOR(12, 3)' },
  { name: 'BITXOR', category: 'Инженерные', signature: 'BITXOR(a, b)', description: 'Побитовое исключающее ИЛИ', example: '=BITXOR(13, 6)' },
  { name: 'BITLSHIFT', category: 'Инженерные', signature: 'BITLSHIFT(число, сдвиг)', description: 'Побитовый сдвиг влево', example: '=BITLSHIFT(4, 2)' },
  { name: 'DELTA', category: 'Инженерные', signature: 'DELTA(a[, b])', description: 'Дельта Кронекера (1 если a = b, иначе 0)', example: '=DELTA(5, 5)' },
  { name: 'GESTEP', category: 'Инженерные', signature: 'GESTEP(число[, порог])', description: 'Ступенчатая функция (1 если число >= порога)', example: '=GESTEP(12, 10)' },

  // === ДИНАМИЧЕСКИЕ МАССИВЫ И ССЫЛКИ (10) ===
  { name: 'UNIQUE', ruAlias: 'УНИК', category: 'Поиск и ссылки', signature: 'UNIQUE(диапазон[, разд])', description: 'Уникальные непустые значения диапазона', example: '=UNIQUE(B2:B6)' },
  { name: 'SORT', ruAlias: 'СОРТ', category: 'Поиск и ссылки', signature: 'SORT(диапазон[, порядок])', description: 'Сортировка диапазона (1 возр., -1 убыв.)', example: '=SORT(C2:C6, -1)' },
  { name: 'FILTER', ruAlias: 'ФИЛЬТР', category: 'Поиск и ссылки', signature: 'FILTER(диапазон, условиеДиап, критерий)', description: 'Фильтрует значения диапазона по критерию', example: '=FILTER(A2:A6, B2:B6, "QA")' },
  { name: 'ADDRESS', ruAlias: 'АДРЕС', category: 'Поиск и ссылки', signature: 'ADDRESS(строка, столбец[, тип])', description: 'Возвращает строковый адрес ячейки ($A$1, A1)', example: '=ADDRESS(3, 2, 4)' },
  { name: 'INDIRECT', ruAlias: 'ДВССЫЛ', category: 'Поиск и ссылки', signature: 'INDIRECT("C2")', description: 'Возвращает значение ячейки по текстовой ссылке', example: '=INDIRECT("C2")' },
  { name: 'OFFSET', ruAlias: 'СМЕЩ', category: 'Поиск и ссылки', signature: 'OFFSET(ячейка, dСтрок, dСтолб)', description: 'Значение ячейки со смещением на (dСтрок, dСтолб)', example: '=OFFSET(A1, 1, 2)' },
  { name: 'ROW', ruAlias: 'СТРОКА', category: 'Поиск и ссылки', signature: 'ROW(ячейка)', description: 'Номер строки указанной ячейки', example: '=ROW(C7)' },
  { name: 'COLUMN', ruAlias: 'СТОЛБЕЦ', category: 'Поиск и ссылки', signature: 'COLUMN(ячейка)', description: 'Порядковый номер столбца ячейки (A=1)', example: '=COLUMN(C7)' },
  { name: 'TEXTSPLIT', ruAlias: 'ТЕКСТРАЗД', category: 'Текст', signature: 'TEXTSPLIT(текст, разд[, индекс])', description: 'Разбивает текст по разделителю (или возвращает N-ю часть)', example: '=TEXTSPLIT("A-B-C", "-", 2)' },
  { name: 'ARRAYTOTEXT', ruAlias: 'МАССИВВТЕКСТ', category: 'Текст', signature: 'ARRAYTOTEXT(диапазон)', description: 'Преобразует значения диапазона в текстовый список', example: '=ARRAYTOTEXT(A2:A4)' },

  // === РАСШИРЕННЫЕ ИНЖЕНЕРНЫЕ И КОМПЛЕКСНЫЕ ЧИСЛА (14) ===
  { name: 'BITRSHIFT', ruAlias: 'БИТСДВИГП', category: 'Инженерные', signature: 'BITRSHIFT(число, сдвиг)', description: 'Побитовый сдвиг вправо', example: '=BITRSHIFT(16, 2)' },
  { name: 'BIN2HEX', ruAlias: 'ДВВШЕСТН', category: 'Инженерные', signature: 'BIN2HEX("11111111")', description: 'Из двоичной в шестнадцатеричную систему', example: '=BIN2HEX("11111111")' },
  { name: 'HEX2BIN', ruAlias: 'ШЕСТНВДВ', category: 'Инженерные', signature: 'HEX2BIN("F")', description: 'Из шестнадцатеричной в двоичную систему', example: '=HEX2BIN("F")' },
  { name: 'BIN2OCT', ruAlias: 'ДВВВОСЬМ', category: 'Инженерные', signature: 'BIN2OCT("1000")', description: 'Из двоичной в восьмеричную систему', example: '=BIN2OCT("1000")' },
  { name: 'OCT2BIN', ruAlias: 'ВОСЬМВДВ', category: 'Инженерные', signature: 'OCT2BIN("10")', description: 'Из восьмеричной в двоичную систему', example: '=OCT2BIN("10")' },
  { name: 'HEX2OCT', ruAlias: 'ШЕСТНВВОСЬМ', category: 'Инженерные', signature: 'HEX2OCT("10")', description: 'Из шестнадцатеричной в восьмеричную', example: '=HEX2OCT("10")' },
  { name: 'OCT2HEX', ruAlias: 'ВОСЬМВШЕСТН', category: 'Инженерные', signature: 'OCT2HEX("20")', description: 'Из восьмеричной в шестнадцатеричную', example: '=OCT2HEX("20")' },
  { name: 'ERF', ruAlias: 'ФОШ', category: 'Инженерные', signature: 'ERF(x)', description: 'Функция ошибок Гаусса', example: '=ROUND(ERF(1), 4)' },
  { name: 'ERFC', ruAlias: 'ДОПФОШ', category: 'Инженерные', signature: 'ERFC(x)', description: 'Дополнительная функция ошибок (1 - ERF(x))', example: '=ROUND(ERFC(1), 4)' },
  { name: 'COMPLEX', ruAlias: 'КОМПЛЕКСН', category: 'Инженерные', signature: 'COMPLEX(real, imag)', description: 'Формирует комплексное число a+bi', example: '=COMPLEX(3, 4)' },
  { name: 'IMREAL', ruAlias: 'МНИМ.ВЕЩ', category: 'Инженерные', signature: 'IMREAL("3+4i")', description: 'Действительная часть комплексного числа', example: '=IMREAL("3+4i")' },
  { name: 'IMAGINARY', ruAlias: 'МНИМ.ЧАСТЬ', category: 'Инженерные', signature: 'IMAGINARY("3+4i")', description: 'Мнимая часть комплексного числа', example: '=IMAGINARY("3+4i")' },
  { name: 'IMABS', ruAlias: 'МНИМ.АБС', category: 'Инженерные', signature: 'IMABS("3+4i")', description: 'Модуль комплексного числа √(a²+b²)', example: '=IMABS("3+4i")' },
  { name: 'IMCONJUGATE', ruAlias: 'МНИМ.СОПРЯЖ', category: 'Инженерные', signature: 'IMCONJUGATE("3+4i")', description: 'Комплексно-сопряжённое число a-bi', example: '=IMCONJUGATE("3+4i")' },

  // === ВЫСШАЯ МАТЕМАТИКА, ТРИГОНОМЕТРИЯ И КОМБИНАТОРИКА (12) ===
  { name: 'COT', category: 'Математика', signature: 'COT(рад)', description: 'Котангенс угла в радианах', example: '=ROUND(COT(RADIANS(45)), 4)' },
  { name: 'CSC', category: 'Математика', signature: 'CSC(рад)', description: 'Косеканс угла (1 / SIN)', example: '=ROUND(CSC(RADIANS(30)), 4)' },
  { name: 'SEC', category: 'Математика', signature: 'SEC(рад)', description: 'Секанс угла (1 / COS)', example: '=ROUND(SEC(RADIANS(60)), 4)' },
  { name: 'ACOT', category: 'Математика', signature: 'ACOT(число)', description: 'Арккотангенс в радианах', example: '=ROUND(DEGREES(ACOT(1)), 1)' },
  { name: 'ASINH', category: 'Математика', signature: 'ASINH(число)', description: 'Гиперболический арксинус', example: '=ROUND(ASINH(1), 4)' },
  { name: 'ACOSH', category: 'Математика', signature: 'ACOSH(число)', description: 'Гиперболический арккосинус (x >= 1)', example: '=ROUND(ACOSH(2), 4)' },
  { name: 'ATANH', category: 'Математика', signature: 'ATANH(число)', description: 'Гиперболический арктангенс (|x| < 1)', example: '=ROUND(ATANH(0.5), 4)' },
  { name: 'COMBINA', category: 'Математика', signature: 'COMBINA(n, k)', description: 'Число сочетаний с повторениями', example: '=COMBINA(4, 3)' },
  { name: 'FACTDOUBLE', ruAlias: 'ДВФАКТР', category: 'Математика', signature: 'FACTDOUBLE(n)', description: 'Двойной факториал n!!', example: '=FACTDOUBLE(6)' },
  { name: 'MULTINOMIAL', ruAlias: 'МУЛЬТИНОМ', category: 'Математика', signature: 'MULTINOMIAL(n1, n2, ...)', description: 'Мультиномиальный коэффициент', example: '=MULTINOMIAL(2, 3, 4)' },
  { name: 'SERIESSUM', ruAlias: 'РЯД.СУММ', category: 'Математика', signature: 'SERIESSUM(x, n, m, диап)', description: 'Сумма степенного ряда ∑ a_i * x^(n + i*m)', example: '=SERIESSUM(2, 0, 1, A1:A3)' },
  { name: 'SUMX2MY2', category: 'Математика', signature: 'SUMX2MY2(диап1, диап2)', description: 'Сумма разностей квадратов ∑(x² - y²)', example: '=SUMX2MY2(C2:C4, D2:D4)' },

  // === РАСШИРЕННЫЕ ФИНАНСЫ И СТАТИСТИКА (10) ===
  { name: 'ISPMT', category: 'Финансы', signature: 'ISPMT(ставка, период, кпер, пс)', description: 'Проценты за период при равномерном погашении долга', example: '=ISPMT(0.1/12, 1, 36, 120000)' },
  { name: 'DOLLARDE', ruAlias: 'ДОЛЛДЕС', category: 'Финансы', signature: 'DOLLARDE(дробь, знам)', description: 'Перевод дробной цены облигации в десятичную', example: '=DOLLARDE(1.02, 16)' },
  { name: 'DOLLARFR', ruAlias: 'ДОЛЛДРОБ', category: 'Финансы', signature: 'DOLLARFR(десят, знам)', description: 'Перевод десятичной цены в дробную', example: '=DOLLARFR(1.125, 16)' },
  { name: 'DISC', ruAlias: 'СКИДКА', category: 'Финансы', signature: 'DISC(дата1, дата2, цена, выкуп)', description: 'Учётная ставка ценной бумаги', example: '=ROUND(DISC("2026-01-01", "2026-07-01", 97, 100), 4)' },
  { name: 'TBILLEQ', category: 'Финансы', signature: 'TBILLEQ(дата1, дата2, дисконт)', description: 'Эквивалентная доходность казначейского векселя', example: '=ROUND(TBILLEQ("2026-01-01", "2026-06-01", 0.08), 4)' },
  { name: 'TBILLYIELD', category: 'Финансы', signature: 'TBILLYIELD(дата1, дата2, цена)', description: 'Доходность казначейского векселя по цене', example: '=ROUND(TBILLYIELD("2026-01-01", "2026-06-01", 96), 4)' },
  { name: 'SUMX2PY2', category: 'Статистика', signature: 'SUMX2PY2(диап1, диап2)', description: 'Сумма сумм квадратов ∑(x² + y²)', example: '=SUMX2PY2(C2:C4, D2:D4)' },
  { name: 'NORMSINV', ruAlias: 'НОРМСТОБР', category: 'Статистика', signature: 'NORMSINV(p)', description: 'Обратное стандартное нормальное распределение (квантиль Z)', example: '=ROUND(NORMSINV(0.975), 2)' },
  { name: 'EXPONDIST', ruAlias: 'ЭКСПРАСП', category: 'Статистика', signature: 'EXPONDIST(x, lambda, интегр)', description: 'Экспоненциальное распределение вероятностей', example: '=ROUND(EXPONDIST(2, 0.5, TRUE), 4)' },
  { name: 'WEIBULL', ruAlias: 'ВЕЙБУЛЛ', category: 'Статистика', signature: 'WEIBULL(x, alpha, beta, интегр)', description: 'Распределение Вейбулла (надёжность/время жизни)', example: '=ROUND(WEIBULL(2, 2, 3, TRUE), 4)' },

  // === EXCEL 365 МАССИВЫ И ПЕРЕМЕННЫЕ (10) ===
  { name: 'LET', ruAlias: 'ПУСТЬ', category: 'Логика', signature: 'LET(имя1, знач1, ..., вычисление)', description: 'Локальные переменные внутри одной формулы', example: '=LET(x, 12, y, 5, x * y + 10)' },
  { name: 'SEQUENCE', ruAlias: 'ПОСЛЕДОВ', category: 'Поиск и ссылки', signature: 'SEQUENCE(кол_во[, столб, старт, шаг])', description: 'Генерирует числовую последовательность', example: '=SEQUENCE(5, 1, 10, 5)' },
  { name: 'TAKE', ruAlias: 'ВЗЯТЬ', category: 'Поиск и ссылки', signature: 'TAKE(диапазон, N)', description: 'Берёт первые N (или последние -N) элементов', example: '=TAKE(A2:A6, 3)' },
  { name: 'DROP', ruAlias: 'УДАЛИТЬ', category: 'Поиск и ссылки', signature: 'DROP(диапазон, N)', description: 'Отбрасывает первые N (или последние -N) элементов', example: '=DROP(A2:A6, 2)' },
  { name: 'VSTACK', ruAlias: 'ВСТЕК', category: 'Поиск и ссылки', signature: 'VSTACK(диап1, диап2)', description: 'Вертикально объединяет диапазоны в один список', example: '=VSTACK(A2:A3, A5:A6)' },
  { name: 'HSTACK', ruAlias: 'ГСТЕК', category: 'Поиск и ссылки', signature: 'HSTACK(диап1, диап2)', description: 'Горизонтально объединяет значения диапазонов', example: '=HSTACK(A2:A2, B2:B2)' },
  { name: 'TOCOL', ruAlias: 'ВСТОЛБ', category: 'Поиск и ссылки', signature: 'TOCOL(диапазон)', description: 'Преобразует таблицу в одномерный столбец', example: '=TOCOL(A2:B3)' },
  { name: 'CHOOSECOLS', ruAlias: 'ВЫБОРСТОЛБ', category: 'Поиск и ссылки', signature: 'CHOOSECOLS(диапазон, №столб)', description: 'Извлекает указанный столбец диапазона', example: '=CHOOSECOLS(A2:C4, 2)' },
  { name: 'CHOOSEROWS', ruAlias: 'ВЫБОРСТРОК', category: 'Поиск и ссылки', signature: 'CHOOSEROWS(диапазон, №строк)', description: 'Извлекает указанную строку диапазона', example: '=CHOOSEROWS(A2:C4, 2)' },
  { name: 'XMATCH', ruAlias: 'ПОИСКПОЗX', category: 'Поиск и ссылки', signature: 'XMATCH(искомое, диапазон[, режим])', description: 'Современный поиск позиции элемента (вкл. обратный)', example: '=XMATCH("QA", B2:B6)' },

  // === ПОЛНАЯ АЛГЕБРА КОМПЛЕКСНЫХ ЧИСЕЛ И БЕССЕЛЬ (12) ===
  { name: 'IMSUM', ruAlias: 'МНИМ.СУММ', category: 'Инженерные', signature: 'IMSUM("1+2i", "3+4i")', description: 'Сумма комплексных чисел', example: '=IMSUM("1+2i", "3+4i")' },
  { name: 'IMSUB', ruAlias: 'МНИМ.РАЗН', category: 'Инженерные', signature: 'IMSUB("5+3i", "2+i")', description: 'Разность комплексных чисел', example: '=IMSUB("5+3i", "2+i")' },
  { name: 'IMPRODUCT', ruAlias: 'МНИМ.ПРОИЗВЕД', category: 'Инженерные', signature: 'IMPRODUCT("1+2i", "3+4i")', description: 'Произведение комплексных чисел', example: '=IMPRODUCT("1+2i", "3+4i")' },
  { name: 'IMDIV', ruAlias: 'МНИМ.ДЕЛ', category: 'Инженерные', signature: 'IMDIV("4+2i", "1+i")', description: 'Частное двух комплексных чисел', example: '=IMDIV("4+2i", "1+i")' },
  { name: 'IMPOWER', ruAlias: 'МНИМ.СТЕПЕНЬ', category: 'Инженерные', signature: 'IMPOWER("1+i", 2)', description: 'Возведение комплексного числа в степень', example: '=IMPOWER("1+i", 2)' },
  { name: 'IMARGUMENT', ruAlias: 'МНИМ.АРГУМЕНТ', category: 'Инженерные', signature: 'IMARGUMENT("1+i")', description: 'Угол (аргумент θ в радианах) комплексного числа', example: '=ROUND(IMARGUMENT("1+i"), 4)' },
  { name: 'IMSQRT', ruAlias: 'МНИМ.КОРЕНЬ', category: 'Инженерные', signature: 'IMSQRT("3+4i")', description: 'Квадратный корень комплексного числа', example: '=IMSQRT("3+4i")' },
  { name: 'IMEXP', ruAlias: 'МНИМ.EXP', category: 'Инженерные', signature: 'IMEXP("0+1i")', description: 'Экспонента комплексного числа e^(a+bi)', example: '=IMEXP("0+0i")' },
  { name: 'IMLN', ruAlias: 'МНИМ.LN', category: 'Инженерные', signature: 'IMLN("1+i")', description: 'Натуральный логарифм комплексного числа', example: '=IMLN("1+0i")' },
  { name: 'IMSIN', ruAlias: 'МНИМ.SIN', category: 'Инженерные', signature: 'IMSIN("1+i")', description: 'Синус комплексного числа', example: '=IMSIN("0+0i")' },
  { name: 'IMCOS', ruAlias: 'МНИМ.COS', category: 'Инженерные', signature: 'IMCOS("1+i")', description: 'Косинус комплексного числа', example: '=IMCOS("0+0i")' },
  { name: 'BESSELJ', ruAlias: 'БЕССЕЛЬ.J', category: 'Инженерные', signature: 'BESSELJ(x, n)', description: 'Функция Бесселя первого рода J_n(x)', example: '=ROUND(BESSELJ(1.5, 0), 4)' },

  // === СПЕЦИАЛЬНАЯ МАТЕМАТИКА И ГИПЕРБОЛА (10) ===
  { name: 'CSCH', category: 'Математика', signature: 'CSCH(x)', description: 'Гиперболический косеканс (1 / SINH)', example: '=ROUND(CSCH(1), 4)' },
  { name: 'SECH', category: 'Математика', signature: 'SECH(x)', description: 'Гиперболический секанс (1 / COSH)', example: '=ROUND(SECH(1), 4)' },
  { name: 'COTH', category: 'Математика', signature: 'COTH(x)', description: 'Гиперболический котангенс (1 / TANH)', example: '=ROUND(COTH(1), 4)' },
  { name: 'ACOTH', category: 'Математика', signature: 'ACOTH(x)', description: 'Гиперболический арккотангенс (|x| > 1)', example: '=ROUND(ACOTH(2), 4)' },
  { name: 'GAMMA', ruAlias: 'ГАММА', category: 'Математика', signature: 'GAMMA(x)', description: 'Гамма-функция Эйлера Γ(x)', example: '=ROUND(GAMMA(5), 2)' },
  { name: 'GAMMALN', ruAlias: 'ГАММАНЛОГ', category: 'Математика', signature: 'GAMMALN(x)', description: 'Натуральный логарифм гамма-функции ln(Γ(x))', example: '=ROUND(GAMMALN(5), 4)' },
  { name: 'PERMUTATIONA', category: 'Математика', signature: 'PERMUTATIONA(n, k)', description: 'Число перестановок с повторениями n^k', example: '=PERMUTATIONA(3, 2)' },
  { name: 'ISO.CEILING', category: 'Математика', signature: 'ISO.CEILING(число[, шаг])', description: 'Округление вверх по стандарту ISO', example: '=ISO.CEILING(4.3, 1)' },
  { name: 'FLOOR.MATH', category: 'Математика', signature: 'FLOOR.MATH(число[, шаг])', description: 'Математическое округление вниз к ближайшему кратному', example: '=FLOOR.MATH(24.3, 5)' },
  { name: 'CEILING.MATH', category: 'Математика', signature: 'CEILING.MATH(число[, шаг])', description: 'Математическое округление вверх к ближайшему кратному', example: '=CEILING.MATH(24.3, 5)' },

  // === РАСПРЕДЕЛЕНИЯ И КВАНТИЛИ СТАТИСТИКИ (10) ===
  { name: 'LOGNORM.DIST', ruAlias: 'ЛОГНОРМ.РАСП', category: 'Статистика', signature: 'LOGNORM.DIST(x, mean, sd, cum)', description: 'Логнормальное распределение вероятностей', example: '=ROUND(LOGNORM.DIST(4, 1, 0.5, TRUE), 4)' },
  { name: 'LOGNORM.INV', ruAlias: 'ЛОГНОРМ.ОБР', category: 'Статистика', signature: 'LOGNORM.INV(p, mean, sd)', description: 'Обратное логнормальное распределение', example: '=ROUND(LOGNORM.INV(0.5, 1, 0.5), 4)' },
  { name: 'FISHERINV', ruAlias: 'ФИШЕРОБР', category: 'Статистика', signature: 'FISHERINV(y)', description: 'Обратное преобразование Фишера (tanh)', example: '=ROUND(FISHERINV(0.5), 4)' },
  { name: 'NORMSDIST', ruAlias: 'НОРМСТРАСП', category: 'Статистика', signature: 'NORMSDIST(z)', description: 'Стандартная нормальная функция распределения Φ(z)', example: '=ROUND(NORMSDIST(1.96), 4)' },
  { name: 'NORMINV', ruAlias: 'НОРМОБР', category: 'Статистика', signature: 'NORMINV(p, mean, sd)', description: 'Обратное нормальное распределение', example: '=ROUND(NORMINV(0.975, 100, 15), 2)' },
  { name: 'CONFIDENCE.NORM', ruAlias: 'ДОВЕРИТ.НОРМ', category: 'Статистика', signature: 'CONFIDENCE.NORM(alpha, sd, n)', description: 'Доверительный интервал (нормальный закон)', example: '=ROUND(CONFIDENCE.NORM(0.05, 10, 100), 3)' },
  { name: 'PERCENTILE.INC', category: 'Статистика', signature: 'PERCENTILE.INC(диап, k)', description: 'Персентиль k включительно (0..1)', example: '=PERCENTILE.INC(C2:C6, 0.75)' },
  { name: 'PERCENTILE.EXC', category: 'Статистика', signature: 'PERCENTILE.EXC(диап, k)', description: 'Персентиль k исключительно (0 < k < 1)', example: '=PERCENTILE.EXC(C2:C6, 0.5)' },
  { name: 'QUARTILE.INC', category: 'Статистика', signature: 'QUARTILE.INC(диап, q)', description: 'Квартиль включительно (q = 0..4)', example: '=QUARTILE.INC(C2:C6, 3)' },
  { name: 'QUARTILE.EXC', category: 'Статистика', signature: 'QUARTILE.EXC(диап, q)', description: 'Квартиль исключительно (q = 1..3)', example: '=QUARTILE.EXC(C2:C6, 2)' },

  // === РАСШИРЕННЫЙ ТЕКСТ И ФИНАНСЫ ОБЛИГАЦИЙ (8) ===
  { name: 'ENCODEURL', ruAlias: 'КОДИР.URL', category: 'Текст', signature: 'ENCODEURL(строка)', description: 'URL-кодирование текста для веб-запросов', example: '=ENCODEURL("Привет мир")' },
  { name: 'FIXED', ruAlias: 'ФИКСИРОВАННЫЙ', category: 'Текст', signature: 'FIXED(число[, знаки, безРаздел])', description: 'Форматирует число как текст с фиксированным числом знаков', example: '=FIXED(12345.678, 2)' },
  { name: 'DOLLAR', ruAlias: 'РУБЛЬ', category: 'Текст', signature: 'DOLLAR(число[, знаки])', description: 'Форматирует число в денежную строку', example: '=DOLLAR(12500, 0)' },
  { name: 'T', category: 'Текст', signature: 'T(значение)', description: 'Возвращает текст, если аргумент — текст, иначе пусто', example: '=T(A2)' },
  { name: 'PHONETIC', category: 'Текст', signature: 'PHONETIC(диапазон)', description: 'Склеивает текстовые ячейки диапазона', example: '=PHONETIC(A2:A3)' },
  { name: 'DURATION', ruAlias: 'ДЛИТ', category: 'Финансы', signature: 'DURATION(дата1, дата2, купон, доходн, част)', description: 'Дюрация Маколея для облигации (в годах)', example: '=ROUND(DURATION("2026-01-01", "2031-01-01", 0.08, 0.09, 2), 3)' },
  { name: 'MDURATION', ruAlias: 'МДЛИТ', category: 'Финансы', signature: 'MDURATION(дата1, дата2, купон, доходн, част)', description: 'Модифицированная дюрация облигации', example: '=ROUND(MDURATION("2026-01-01", "2031-01-01", 0.08, 0.09, 2), 3)' },
  { name: 'PRICEDISC', ruAlias: 'ЦЕНАСКИДКА', category: 'Финансы', signature: 'PRICEDISC(дата1, дата2, дисконт, выкуп)', description: 'Цена дисконтной ценной бумаги за 100 номинала', example: '=ROUND(PRICEDISC("2026-01-01", "2026-07-01", 0.06, 100), 2)' },
];

const COL_LETTERS = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ';

export function colIndexToLetter(index: number): string {
  if (index < 26) return COL_LETTERS[index] || 'A';
  const first = Math.floor(index / 26) - 1;
  const second = index % 26;
  return `${COL_LETTERS[first] || 'A'}${COL_LETTERS[second] || 'A'}`;
}

export function letterToColIndex(letter: string): number {
  const upper = letter.toUpperCase();
  let acc = 0;
  for (let i = 0; i < upper.length; i += 1) {
    const idx = COL_LETTERS.indexOf(upper[i]);
    if (idx < 0) return -1;
    acc = acc * 26 + (idx + 1);
  }
  return acc - 1;
}

export function parseCellRef(ref: string): { col: number; row: number } | null {
  const cleaned = ref.trim().replace(/\$/g, '');
  const match = /^([A-Z]+)(\d+)$/i.exec(cleaned);
  if (!match) return null;
  const col = letterToColIndex(match[1]);
  const row = Number(match[2]);
  if (col < 0 || !Number.isFinite(row) || row < 1) return null;
  return { col, row };
}

export function expandRange(startRef: string, endRef: string): string[] {
  const start = parseCellRef(startRef);
  const end = parseCellRef(endRef);
  if (!start || !end) return [];
  const minCol = Math.min(start.col, end.col);
  const maxCol = Math.max(start.col, end.col);
  const minRow = Math.min(start.row, end.row);
  const maxRow = Math.max(start.row, end.row);

  const cells: string[] = [];
  for (let r = minRow; r <= maxRow; r += 1) {
    for (let c = minCol; c <= maxCol; c += 1) {
      cells.push(`${colIndexToLetter(c)}${r}`);
    }
  }
  return cells;
}

function splitTopLevelArgs(raw: string): string[] {
  const result: string[] = [];
  let depth = 0;
  let inQuote: '"' | "'" | null = null;
  let current = '';

  for (let i = 0; i < raw.length; i += 1) {
    const ch = raw[i];
    if (inQuote) {
      current += ch;
      if (ch === inQuote) inQuote = null;
      continue;
    }
    if (ch === '"' || ch === "'") {
      inQuote = ch;
      current += ch;
      continue;
    }
    if (ch === '(') {
      depth += 1;
      current += ch;
      continue;
    }
    if (ch === ')') {
      depth = Math.max(0, depth - 1);
      current += ch;
      continue;
    }
    if ((ch === ',' || ch === ';') && depth === 0) {
      result.push(current.trim());
      current = '';
      continue;
    }
    current += ch;
  }
  if (current.trim() !== '') result.push(current.trim());
  return result;
}

export function safeEvalArithmetic(expr: string): number {
  const cleaned = expr.replace(/\s+/g, '');
  if (!cleaned || !/^[0-9eE+\-*/^().]+$/.test(cleaned)) {
    return NaN;
  }

  let pos = 0;

  function parseExpression(): number {
    let left = parseTerm();
    while (pos < cleaned.length && (cleaned[pos] === '+' || cleaned[pos] === '-')) {
      const op = cleaned[pos++];
      const right = parseTerm();
      left = op === '+' ? left + right : left - right;
    }
    return left;
  }

  function parseTerm(): number {
    let left = parsePower();
    while (pos < cleaned.length && (cleaned[pos] === '*' || cleaned[pos] === '/')) {
      const op = cleaned[pos++];
      const right = parsePower();
      if (op === '/') {
        if (right === 0) return NaN;
        left = left / right;
      } else {
        left = left * right;
      }
    }
    return left;
  }

  function parsePower(): number {
    let base = parseFactor();
    while (pos < cleaned.length && cleaned[pos] === '^') {
      pos++;
      const exp = parseFactor();
      base = base ** exp;
    }
    return base;
  }

  function parseFactor(): number {
    if (cleaned[pos] === '+') {
      pos++;
      return parseFactor();
    }
    if (cleaned[pos] === '-') {
      pos++;
      return -parseFactor();
    }
    if (cleaned[pos] === '(') {
      pos++;
      const val = parseExpression();
      if (cleaned[pos] === ')') pos++;
      return val;
    }
    const start = pos;
    while (pos < cleaned.length && /[0-9.]/.test(cleaned[pos])) {
      pos++;
    }
    // Scientific notation support e.g. 1.5e-4
    if (pos > start && (cleaned[pos] === 'e' || cleaned[pos] === 'E')) {
      pos++;
      if (cleaned[pos] === '+' || cleaned[pos] === '-') pos++;
      while (pos < cleaned.length && /[0-9]/.test(cleaned[pos])) {
        pos++;
      }
    }
    if (start === pos) return NaN;
    return Number(cleaned.slice(start, pos));
  }

  const result = parseExpression();
  if (pos !== cleaned.length) return NaN;
  return result;
}

function matchesCriterion(rawVal: string, criterionRaw: string): boolean {
  const crit = criterionRaw.trim().replace(/^["']|["']$/g, '');
  const cmp = /^(>=|<=|!=|<>|>|<|=)(.+)$/.exec(crit);
  if (cmp) {
    const op = cmp[1];
    const targetNum = Number(cmp[2].trim().replace(',', '.'));
    const valNum = Number(rawVal.trim().replace(',', '.'));
    if (Number.isFinite(targetNum) && Number.isFinite(valNum)) {
      if (op === '>') return valNum > targetNum;
      if (op === '<') return valNum < targetNum;
      if (op === '>=') return valNum >= targetNum;
      if (op === '<=') return valNum <= targetNum;
      if (op === '=') return valNum === targetNum;
      if (op === '!=' || op === '<>') return valNum !== targetNum;
    }
  }
  return rawVal.trim().toLowerCase() === crit.toLowerCase();
}

function parseExcelDate(input: string): Date | null {
  const s = input.trim().replace(/^["']|["']$/g, '');
  if (!s) return null;
  // DD.MM.YYYY
  const ruMatch = /^(\d{1,2})\.(\d{1,2})\.(\d{4})/.exec(s);
  if (ruMatch) {
    const d = new Date(Number(ruMatch[3]), Number(ruMatch[2]) - 1, Number(ruMatch[1]));
    return Number.isNaN(d.getTime()) ? null : d;
  }
  // YYYY-MM-DD
  const isoMatch = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(s);
  if (isoMatch) {
    const d = new Date(Number(isoMatch[1]), Number(isoMatch[2]) - 1, Number(isoMatch[3]));
    return Number.isNaN(d.getTime()) ? null : d;
  }
  const parsed = new Date(s);
  return Number.isNaN(parsed.getTime()) ? null : parsed;
}

function formatRuDate(d: Date): string {
  const dd = String(d.getDate()).padStart(2, '0');
  const mm = String(d.getMonth() + 1).padStart(2, '0');
  const yyyy = d.getFullYear();
  return `${dd}.${mm}.${yyyy}`;
}

function gcdTwo(a: number, b: number): number {
  let x = Math.abs(Math.trunc(a));
  let y = Math.abs(Math.trunc(b));
  while (y !== 0) {
    const t = y;
    y = x % y;
    x = t;
  }
  return x;
}

function factorial(n: number): number {
  const k = Math.trunc(n);
  if (k < 0 || k > 170) return NaN;
  let res = 1;
  for (let i = 2; i <= k; i += 1) res *= i;
  return res;
}

function computeIrr(cashflows: number[]): number {
  if (cashflows.length < 2) return NaN;
  let rate = 0.1;
  for (let iter = 0; iter < 100; iter += 1) {
    let npv = 0;
    let dNpv = 0;
    for (let t = 0; t < cashflows.length; t += 1) {
      const denom = (1 + rate) ** t;
      npv += cashflows[t] / denom;
      if (t > 0) dNpv -= (t * cashflows[t]) / ((1 + rate) ** (t + 1));
    }
    if (Math.abs(npv) < 1e-7) return rate;
    if (Math.abs(dNpv) < 1e-12) return NaN;
    rate -= npv / dNpv;
    if (!Number.isFinite(rate) || rate <= -0.9999) return NaN;
  }
  return rate;
}

function computeRate(nper: number, pmt: number, pv: number, fv = 0): number {
  if (nper <= 0) return NaN;
  let rate = 0.05;
  for (let i = 0; i < 100; i += 1) {
    const factor = (1 + rate) ** nper;
    const f = pv * factor + pmt * ((factor - 1) / rate) + fv;
    const df =
      nper * pv * (1 + rate) ** (nper - 1) +
      pmt * ((nper * rate * (1 + rate) ** (nper - 1) - (factor - 1)) / (rate * rate));
    if (Math.abs(f) < 1e-7) return rate;
    if (Math.abs(df) < 1e-12) return NaN;
    rate -= f / df;
    if (!Number.isFinite(rate) || rate <= -0.9999) return NaN;
  }
  return rate;
}

function normalizeRussianFormulaAliases(formula: string): string {
  // Replace Cyrillic Excel function names followed by '(' outside quoted literals
  let out = '';
  let inQuote: '"' | "'" | null = null;
  let i = 0;
  while (i < formula.length) {
    const ch = formula[i];
    if (inQuote) {
      out += ch;
      if (ch === inQuote) inQuote = null;
      i += 1;
      continue;
    }
    if (ch === '"' || ch === "'") {
      inQuote = ch;
      out += ch;
      i += 1;
      continue;
    }
    if (/[А-Яа-яЁё]/.test(ch)) {
      let j = i;
      while (j < formula.length && /[А-Яа-яЁёA-Za-z0-9.]/.test(formula[j])) j += 1;
      const word = formula.slice(i, j);
      const upper = word.toUpperCase();
      // Check if followed by optional whitespace and '('
      let k = j;
      while (k < formula.length && formula[k] === ' ') k += 1;
      if (formula[k] === '(' && RU_EXCEL_FUNCTION_ALIASES[upper]) {
        out += RU_EXCEL_FUNCTION_ALIASES[upper];
      } else if (upper === 'ИСТИНА') {
        out += 'TRUE';
      } else if (upper === 'ЛОЖЬ') {
        out += 'FALSE';
      } else {
        out += word;
      }
      i = j;
      continue;
    }
    out += ch;
    i += 1;
  }
  return out;
}

function toRomanNumeral(num: number): string {
  const n = Math.trunc(num);
  if (n <= 0 || n >= 4000) return '#VALUE!';
  const pairs: Array<[number, string]> = [
    [1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'],
    [100, 'C'], [90, 'XC'], [50, 'L'], [40, 'XL'],
    [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I'],
  ];
  let rem = n;
  let res = '';
  for (const [val, sym] of pairs) {
    while (rem >= val) {
      res += sym;
      rem -= val;
    }
  }
  return res;
}

function fromRomanNumeral(str: string): number {
  const s = str.trim().toUpperCase();
  if (!/^[IVXLCDM]+$/.test(s)) return NaN;
  const map: Record<string, number> = { I: 1, V: 5, X: 10, L: 50, C: 100, D: 500, M: 1000 };
  let total = 0;
  for (let i = 0; i < s.length; i += 1) {
    const cur = map[s[i]];
    const next = map[s[i + 1]] ?? 0;
    total += cur < next ? -cur : cur;
  }
  return total;
}

function convertUnits(val: number, fromU: string, toU: string): number {
  const f = fromU.trim();
  const t = toU.trim();
  if (f === t) return val;
  // Temperature
  if (['C', 'F', 'K'].includes(f) && ['C', 'F', 'K'].includes(t)) {
    const c = f === 'C' ? val : f === 'F' ? ((val - 32) * 5) / 9 : val - 273.15;
    return t === 'C' ? c : t === 'F' ? (c * 9) / 5 + 32 : c + 273.15;
  }
  const lengthToM: Record<string, number> = {
    m: 1, km: 1000, cm: 0.01, mm: 0.001, mi: 1609.344, yd: 0.9144, ft: 0.3048, in: 0.0254,
  };
  if (f in lengthToM && t in lengthToM) return (val * lengthToM[f]) / lengthToM[t];
  const massToKg: Record<string, number> = {
    kg: 1, g: 0.001, mg: 0.000001, t: 1000, lb: 0.45359237, oz: 0.028349523125,
  };
  if (f in massToKg && t in massToKg) return (val * massToKg[f]) / massToKg[t];
  const timeToS: Record<string, number> = {
    s: 1, sec: 1, min: 60, mn: 60, h: 3600, hr: 3600, d: 86400, day: 86400,
  };
  if (f in timeToS && t in timeToS) return (val * timeToS[f]) / timeToS[t];
  return NaN;
}

function erfApprox(x: number): number {
  const sign = x < 0 ? -1 : 1;
  const ax = Math.abs(x);
  const t = 1 / (1 + 0.3275911 * ax);
  const y =
    1 -
    (((((1.061405429 * t - 1.453152027) * t + 1.421413741) * t - 0.284496736) * t + 0.254829592) *
      t) *
      Math.exp(-ax * ax);
  return sign * y;
}

function normSInvApprox(p: number): number {
  if (p <= 0 || p >= 1) return NaN;
  // Acklam's rational approximation for inverse standard normal CDF
  const a = [-3.969683028665376e1, 2.209460984245205e2, -2.759285104469687e2, 1.38357751867269e2, -3.066479806614716e1, 2.506628277459239];
  const b = [-5.447609879822406e1, 1.615858368580409e2, -1.556989798598866e2, 6.680131188771972e1, -1.328068155288572e1];
  const c = [-7.784894002430293e-3, -3.223964580411365e-1, -2.400758277161838, -2.549732539343734, 4.374664141464968, 2.938163982698783];
  const d = [7.784695709041462e-3, 3.224671290700398e-1, 2.445134137142996, 3.754408661907416];
  const pLow = 0.02425;
  const pHigh = 1 - pLow;
  if (p < pLow) {
    const q = Math.sqrt(-2 * Math.log(p));
    return (((((c[0] * q + c[1]) * q + c[2]) * q + c[3]) * q + c[4]) * q + c[5]) / ((((d[0] * q + d[1]) * q + d[2]) * q + d[3]) * q + 1);
  }
  if (p <= pHigh) {
    const q = p - 0.5;
    const r = q * q;
    return ((((((a[0] * r + a[1]) * r + a[2]) * r + a[3]) * r + a[4]) * r + a[5]) * q) / (((((b[0] * r + b[1]) * r + b[2]) * r + b[3]) * r + b[4]) * r + 1);
  }
  const q = Math.sqrt(-2 * Math.log(1 - p));
  return -(((((c[0] * q + c[1]) * q + c[2]) * q + c[3]) * q + c[4]) * q + c[5]) / ((((d[0] * q + d[1]) * q + d[2]) * q + d[3]) * q + 1);
}

function parseComplexStr(raw: string): { re: number; im: number } | null {
  const s = raw.replace(/\s+/g, '').toLowerCase();
  if (!s) return null;
  if (!s.includes('i') && !s.includes('j')) {
    const re = Number(s.replace(',', '.'));
    return Number.isFinite(re) ? { re, im: 0 } : null;
  }
  const normalized = s.replace(/j/g, 'i');
  if (normalized === 'i' || normalized === '+i') return { re: 0, im: 1 };
  if (normalized === '-i') return { re: 0, im: -1 };
  const m = /^([+-]?\d*(?:\.\d+)?)?([+-]\d*(?:\.\d+)?)?i$/.exec(normalized);
  if (!m) return null;
  if (m[2] !== undefined) {
    const re = m[1] ? Number(m[1]) : 0;
    const imStr = m[2];
    const im = imStr === '+' ? 1 : imStr === '-' ? -1 : Number(imStr);
    return Number.isFinite(re) && Number.isFinite(im) ? { re, im } : null;
  }
  const imStr = m[1] || '1';
  const im = imStr === '+' ? 1 : imStr === '-' ? -1 : Number(imStr);
  return Number.isFinite(im) ? { re: 0, im } : null;
}

function formatComplexStr(re: number, im: number): string {
  const r = Number(re.toFixed(6));
  const i = Number(im.toFixed(6));
  if (i === 0) return String(r);
  const imPart = i === 1 ? 'i' : i === -1 ? '-i' : `${i}i`;
  if (r === 0) return imPart;
  return i > 0 ? `${r}+${imPart}` : `${r}${imPart}`;
}

function gammaLanczos(z: number): number {
  if (z <= 0 && Number.isInteger(z)) return NaN;
  const g = 7;
  const p = [
    0.99999999999980993,
    676.5203681218851,
    -1259.1392167224028,
    771.32342877765313,
    -176.61502916214059,
    12.507343278686905,
    -0.13857109526572012,
    9.9843695780195716e-6,
    1.5056327351493116e-7,
  ];
  if (z < 0.5) return Math.PI / (Math.sin(Math.PI * z) * gammaLanczos(1 - z));
  const z1 = z - 1;
  let x = p[0];
  for (let i = 1; i < g + 2; i += 1) x += p[i] / (z1 + i);
  const t = z1 + g + 0.5;
  return Math.sqrt(2 * Math.PI) * t ** (z1 + 0.5) * Math.exp(-t) * x;
}

function besselJApprox(x: number, nRaw: number): number {
  const n = Math.trunc(nRaw);
  if (n < 0 || !Number.isFinite(x)) return NaN;
  let sum = 0;
  for (let k = 0; k < 25; k += 1) {
    const term = ((-1) ** k / (factorial(k) * factorial(n + k))) * (x / 2) ** (2 * k + n);
    if (!Number.isFinite(term)) break;
    sum += term;
    if (Math.abs(term) < 1e-12) break;
  }
  return sum;
}

function substituteNamedRanges(formula: string, namedRanges?: NamedRangesMap): string {
  if (!namedRanges) return formula;
  const entries = Object.entries(namedRanges).filter(([k, v]) => k.trim() && v.trim());
  if (entries.length === 0) return formula;
  // Sort longest names first to avoid partial collisions
  entries.sort((a, b) => b[0].length - a[0].length);
  let out = formula;
  for (const [name, target] of entries) {
    const escaped = name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const regex = new RegExp(`(?<![A-Za-zА-Яа-яЁё0-9_"])${escaped}(?![A-Za-zА-Яа-яЁё0-9_("])`, 'gi');
    out = out.replace(regex, target);
  }
  return out;
}

export function extractPrecedentRefs(formula: string, namedRanges?: NamedRangesMap): string[] {
  if (!formula.trim().startsWith('=')) return [];
  const normalized = substituteNamedRanges(normalizeRussianFormulaAliases(formula.slice(1)), namedRanges);
  const refs = new Set<string>();
  // Expand ranges first
  normalized.replace(/\$?([A-Z]+)\$?(\d+)\s*:\s*\$?([A-Z]+)\$?(\d+)/gi, (_m, c1, r1, c2, r2) => {
    for (const ref of expandRange(`${c1}${r1}`, `${c2}${r2}`)) refs.add(ref);
    return '';
  });
  // Single refs
  normalized.replace(/(?<![A-Z0-9_])\$?([A-Z]+)\$?(\d+)\b/gi, (_m, c, r) => {
    refs.add(`${c.toUpperCase()}${r}`);
    return '';
  });
  return Array.from(refs);
}

export interface GoalSeekResult {
  converged: boolean;
  solutionValue: number;
  achievedTarget: number;
  iterations: number;
}

export function solveGoalSeek(
  grid: CellGrid,
  targetCell: string,
  targetValue: number,
  changingCell: string,
  namedRanges?: NamedRangesMap
): GoalSeekResult {
  const tRef = targetCell.replace(/\$/g, '').toUpperCase();
  const cRef = changingCell.replace(/\$/g, '').toUpperCase();
  const evalAt = (x: number): number => {
    const trialGrid: CellGrid = { ...grid, [cRef]: String(x) };
    const out = evaluateCellValue(tRef, trialGrid, new Set(), namedRanges);
    return Number(out.replace(',', '.'));
  };

  const initialRaw = Number((grid[cRef] ?? '0').replace(',', '.'));
  let x0 = Number.isFinite(initialRaw) ? initialRaw : 1;
  let x1 = x0 === 0 ? 1 : x0 * 1.05 + 0.1;
  let f0 = evalAt(x0) - targetValue;
  let f1 = evalAt(x1) - targetValue;
  let bestX = Math.abs(f0) <= Math.abs(f1) ? x0 : x1;
  let bestErr = Math.min(Math.abs(f0), Math.abs(f1));

  for (let iter = 1; iter <= 80; iter += 1) {
    if (!Number.isFinite(f1)) break;
    if (Math.abs(f1) < 1e-5) {
      return {
        converged: true,
        solutionValue: Number(x1.toFixed(6)),
        achievedTarget: Number((f1 + targetValue).toFixed(4)),
        iterations: iter,
      };
    }
    const denom = f1 - f0;
    let x2: number;
    if (Math.abs(denom) < 1e-12) {
      x2 = x1 + (Math.abs(x1) * 0.1 + 1);
    } else {
      const step = (f1 * (x1 - x0)) / denom;
      const maxStep = Math.max(Math.abs(x1) * 2, 1e6);
      const clampedStep = Math.max(-maxStep, Math.min(maxStep, step));
      x2 = x1 - clampedStep;
    }
    const f2 = evalAt(x2) - targetValue;
    if (Number.isFinite(f2) && Math.abs(f2) < bestErr) {
      bestErr = Math.abs(f2);
      bestX = x2;
    }
    x0 = x1;
    f0 = f1;
    x1 = x2;
    f1 = f2;
  }

  const finalVal = evalAt(bestX);
  return {
    converged: Number.isFinite(finalVal) && Math.abs(finalVal - targetValue) < Math.max(1e-2, Math.abs(targetValue) * 1e-3),
    solutionValue: Number(bestX.toFixed(4)),
    achievedTarget: Number.isFinite(finalVal) ? Number(finalVal.toFixed(4)) : NaN,
    iterations: 80,
  };
}

export function evaluateCellValue(
  cellId: string,
  grid: CellGrid,
  visited: Set<string> = new Set(),
  namedRanges?: NamedRangesMap,
  activeMemo?: Map<string, string>
): string {
  const raw = grid[cellId] ?? '';
  if (!raw.startsWith('=')) return raw;

  const upperId = cellId.toUpperCase();
  const isSynthetic = upperId === '__SUB__' || upperId === '__LET__';
  const memo = activeMemo ?? new Map<string, string>();
  if (!isSynthetic && memo.has(upperId)) {
    return memo.get(upperId)!;
  }

  const res = evaluateCellValueUncached(cellId, grid, visited, namedRanges, memo);
  if (!isSynthetic && res !== '#CYCLE!') {
    memo.set(upperId, res);
  }
  return res;
}

function evaluateCellValueUncached(
  cellId: string,
  grid: CellGrid,
  visited: Set<string> = new Set(),
  namedRanges?: NamedRangesMap,
  memo?: Map<string, string>
): string {
  const raw = grid[cellId] ?? '';
  if (!raw.startsWith('=')) return raw;

  const upperId = cellId.toUpperCase();
  if (visited.has(upperId)) {
    return '#CYCLE!';
  }

  const nextVisited = new Set(visited);
  nextVisited.add(upperId);

  const rawFormula = raw.slice(1).trim();
  if (!rawFormula) return '';
  const formula = substituteNamedRanges(normalizeRussianFormulaAliases(rawFormula), namedRanges);

  const evalSub = (exprStr: string): string =>
    evaluateCellValue('__SUB__', { ...grid, __SUB__: `=${exprStr}` }, nextVisited, namedRanges, memo);

  const getRawOrEvaluated = (ref: string): string => {
    const cleanRef = ref.replace(/\$/g, '').toUpperCase();
    return evaluateCellValue(cleanRef, grid, nextVisited, namedRanges, memo);
  };

  const getNumeric = (ref: string): number => {
    const val = getRawOrEvaluated(ref);
    if (val.startsWith('#')) return NaN;
    const num = Number(val.replace(',', '.'));
    return Number.isFinite(num) ? num : 0;
  };

  const resolveStringArg = (arg: string): string => {
    const t = arg.trim();
    if (/^\$?[A-Z]+\$?\d+$/i.test(t)) return getRawOrEvaluated(t);
    if (/^[A-Z_][A-Z0-9_]*\s*\(/i.test(t)) {
      return evalSub(t);
    }
    return t.replace(/^["']|["']$/g, '');
  };

  const resolveNumArg = (arg: string): number => {
    const t = arg.trim();
    if (/^\$?[A-Z]+\$?\d+$/i.test(t)) return getNumeric(t);
    if (/^[A-Z_][A-Z0-9_]*\s*\(/i.test(t)) {
      const sub = evalSub(t);
      return Number(sub.replace(',', '.'));
    }
    const replaced = t.replace(/(?<![A-Z0-9_])\$?([A-Z]+)\$?(\d+)\b/gi, (_m, c: string, r: string) =>
      String(getNumeric(`${c}${r}`))
    );
    return safeEvalArithmetic(replaced);
  };

  const collectNumericArgs = (argsList: string[]): number[] => {
    const values: number[] = [];
    for (const part of argsList) {
      if (part.includes(':')) {
        const [start, end] = part.split(':');
        for (const ref of expandRange(start, end)) {
          const rawCell = grid[ref];
          if (rawCell !== undefined && rawCell.trim() !== '') {
            values.push(getNumeric(ref));
          }
        }
      } else if (/^\$?[A-Z]+\$?\d+$/i.test(part)) {
        const v = getRawOrEvaluated(part);
        if (v.trim() !== '') values.push(getNumeric(part));
      } else {
        const n = resolveNumArg(part);
        if (Number.isFinite(n)) values.push(n);
      }
    }
    return values;
  };

  const evalBooleanCond = (condRaw: string): boolean => {
    const trimmed = condRaw.trim();
    if (/^TRUE$/i.test(trimmed)) return true;
    if (/^FALSE$/i.test(trimmed)) return false;

    const andM = /^AND\s*\((.+)\)$/i.exec(trimmed);
    if (andM) return splitTopLevelArgs(andM[1]).every((p) => evalBooleanCond(p));

    const orM = /^OR\s*\((.+)\)$/i.exec(trimmed);
    if (orM) return splitTopLevelArgs(orM[1]).some((p) => evalBooleanCond(p));

    const xorM = /^XOR\s*\((.+)\)$/i.exec(trimmed);
    if (xorM) {
      const trueCount = splitTopLevelArgs(xorM[1]).filter((p) => evalBooleanCond(p)).length;
      return trueCount % 2 === 1;
    }

    const notM = /^NOT\s*\((.+)\)$/i.exec(trimmed);
    if (notM) return !evalBooleanCond(notM[1]);

    const cmpMatch = /^(.+?)(>=|<=|!=|<>|=|>|<)(.+)$/.exec(trimmed);
    if (cmpMatch) {
      const lhsRaw = cmpMatch[1].trim();
      const rhsRaw = cmpMatch[3].trim();
      const op = cmpMatch[2];
      const lhsNum = resolveNumArg(lhsRaw);
      const rhsNum = resolveNumArg(rhsRaw);
      if (Number.isFinite(lhsNum) && Number.isFinite(rhsNum)) {
        if (op === '>') return lhsNum > rhsNum;
        if (op === '<') return lhsNum < rhsNum;
        if (op === '>=') return lhsNum >= rhsNum;
        if (op === '<=') return lhsNum <= rhsNum;
        if (op === '=') return lhsNum === rhsNum;
        if (op === '!=' || op === '<>') return lhsNum !== rhsNum;
      }
      const lhsStr = resolveStringArg(lhsRaw).toLowerCase();
      const rhsStr = resolveStringArg(rhsRaw).toLowerCase();
      if (op === '=') return lhsStr === rhsStr;
      if (op === '!=' || op === '<>') return lhsStr !== rhsStr;
      return false;
    }

    if (/^(ISBLANK|ISNUMBER|ISTEXT|ISERROR|ISNA|ISLOGICAL|ISEVEN|ISODD|EXACT)\s*\(/i.test(trimmed)) {
      return evalSub(trimmed) === 'TRUE';
    }

    const num = resolveNumArg(trimmed);
    return Number.isFinite(num) && num !== 0;
  };

  // === ZERO-ARG DATE & TIME ===
  if (/^TODAY\s*\(\s*\)$/i.test(formula)) {
    return formatRuDate(new Date());
  }
  if (/^NOW\s*\(\s*\)$/i.test(formula)) {
    return new Date().toLocaleString('ru-RU', {
      day: '2-digit',
      month: '2-digit',
      year: 'numeric',
      hour: '2-digit',
      minute: '2-digit',
    });
  }

  // === DATE CONSTRUCTORS & TRANSFORMS ===
  const dateMatch = /^DATE\s*\((.+)\)$/i.exec(formula);
  if (dateMatch) {
    const p = splitTopLevelArgs(dateMatch[1]);
    if (p.length >= 3) {
      const d = new Date(resolveNumArg(p[0]), resolveNumArg(p[1]) - 1, resolveNumArg(p[2]));
      return Number.isNaN(d.getTime()) ? '#VALUE!' : formatRuDate(d);
    }
  }

  const edateMatch = /^(EDATE|EOMONTH)\s*\((.+)\)$/i.exec(formula);
  if (edateMatch) {
    const fn = edateMatch[1].toUpperCase();
    const p = splitTopLevelArgs(edateMatch[2]);
    if (p.length >= 2) {
      const base = parseExcelDate(resolveStringArg(p[0]));
      const months = Math.trunc(resolveNumArg(p[1]));
      if (!base || !Number.isFinite(months)) return '#VALUE!';
      const next =
        fn === 'EOMONTH'
          ? new Date(base.getFullYear(), base.getMonth() + months + 1, 0)
          : new Date(base.getFullYear(), base.getMonth() + months, base.getDate());
      return formatRuDate(next);
    }
  }

  // === EXTENDED DATE/TIME (WORKDAY, TIME) ===
  const workdayMatch = /^WORKDAY\s*\((.+)\)$/i.exec(formula);
  if (workdayMatch) {
    const p = splitTopLevelArgs(workdayMatch[1]);
    if (p.length >= 2) {
      const base = parseExcelDate(resolveStringArg(p[0]));
      let days = Math.trunc(resolveNumArg(p[1]));
      if (!base || !Number.isFinite(days)) return '#VALUE!';
      const cur = new Date(base.getFullYear(), base.getMonth(), base.getDate());
      const dir = days >= 0 ? 1 : -1;
      let left = Math.abs(days);
      while (left > 0) {
        cur.setDate(cur.getDate() + dir);
        const dow = cur.getDay();
        if (dow !== 0 && dow !== 6) left -= 1;
      }
      return formatRuDate(cur);
    }
  }

  const timeMatch = /^TIME\s*\((.+)\)$/i.exec(formula);
  if (timeMatch) {
    const p = splitTopLevelArgs(timeMatch[1]);
    if (p.length >= 3) {
      const h = ((Math.trunc(resolveNumArg(p[0])) % 24) + 24) % 24;
      const m = ((Math.trunc(resolveNumArg(p[1])) % 60) + 60) % 60;
      const s = ((Math.trunc(resolveNumArg(p[2])) % 60) + 60) % 60;
      return `${String(h).padStart(2, '0')}:${String(m).padStart(2, '0')}:${String(s).padStart(2, '0')}`;
    }
  }

  // === MODERN TEXT & ENGINEERING STRING-RETURNING FUNCTIONS ===
  const textSplitMatch = /^(TEXTBEFORE|TEXTAFTER)\s*\((.+)\)$/i.exec(formula);
  if (textSplitMatch) {
    const fn = textSplitMatch[1].toUpperCase();
    const p = splitTopLevelArgs(textSplitMatch[2]);
    if (p.length >= 2) {
      const src = resolveStringArg(p[0]);
      const delim = resolveStringArg(p[1]);
      const idx = src.indexOf(delim);
      if (idx < 0) return '#N/A';
      return fn === 'TEXTBEFORE' ? src.slice(0, idx) : src.slice(idx + delim.length);
    }
  }

  const romanMatch = /^ROMAN\s*\((.+)\)$/i.exec(formula);
  if (romanMatch) {
    return toRomanNumeral(resolveNumArg(romanMatch[1]));
  }

  const unicharMatch = /^UNICHAR\s*\((.+)\)$/i.exec(formula);
  if (unicharMatch) {
    const code = Math.trunc(resolveNumArg(unicharMatch[1]));
    return Number.isFinite(code) && code > 0 ? String.fromCodePoint(code) : '#VALUE!';
  }

  const baseMatch = /^(BASE|DEC2BIN|DEC2HEX|DEC2OCT)\s*\((.+)\)$/i.exec(formula);
  if (baseMatch) {
    const fn = baseMatch[1].toUpperCase();
    const p = splitTopLevelArgs(baseMatch[2]);
    const val = Math.trunc(resolveNumArg(p[0] || '0'));
    if (!Number.isFinite(val)) return '#VALUE!';
    const radix = fn === 'DEC2BIN' ? 2 : fn === 'DEC2HEX' ? 16 : fn === 'DEC2OCT' ? 8 : Math.trunc(resolveNumArg(p[1] || '10'));
    if (radix < 2 || radix > 36) return '#NUM!';
    const minLen = fn === 'BASE' && p[2] ? Math.trunc(resolveNumArg(p[2])) : 0;
    const rawStr = Math.abs(val).toString(radix).toUpperCase();
    const padded = minLen > 0 ? rawStr.padStart(minLen, '0') : rawStr;
    return val < 0 ? `-${padded}` : padded;
  }

  const valToTextMatch = /^VALUETOTEXT\s*\((.+)\)$/i.exec(formula);
  if (valToTextMatch) {
    return resolveStringArg(valToTextMatch[1]);
  }

  const tFnMatch = /^T\s*\((.+)\)$/i.exec(formula);
  if (tFnMatch) {
    const evaluated = /^\$?[A-Z]+\$?\d+$/i.test(tFnMatch[1].trim())
      ? getRawOrEvaluated(tFnMatch[1])
      : resolveStringArg(tFnMatch[1]);
    const asNum = Number(evaluated.replace(',', '.'));
    return evaluated !== '' && !Number.isFinite(asNum) && !/^(TRUE|FALSE)$/i.test(evaluated) ? evaluated : '';
  }

  // === DYNAMIC ARRAYS, REFERENCES & COMPLEX STRING FUNCTIONS ===
  const uniqueMatch = /^UNIQUE\s*\((.+)\)$/i.exec(formula);
  if (uniqueMatch) {
    const p = splitTopLevelArgs(uniqueMatch[1]);
    if (p.length >= 1 && p[0].includes(':')) {
      const [s, e] = p[0].split(':');
      const sep = p[1] ? resolveStringArg(p[1]) : ', ';
      const seen = new Set<string>();
      const out: string[] = [];
      for (const ref of expandRange(s, e)) {
        const v = getRawOrEvaluated(ref).trim();
        if (v && !seen.has(v.toLowerCase())) {
          seen.add(v.toLowerCase());
          out.push(v);
        }
      }
      return out.join(sep);
    }
  }

  const sortMatch = /^SORT\s*\((.+)\)$/i.exec(formula);
  if (sortMatch) {
    const p = splitTopLevelArgs(sortMatch[1]);
    if (p.length >= 1 && p[0].includes(':')) {
      const [s, e] = p[0].split(':');
      const order = p[1] ? resolveNumArg(p[1]) : 1;
      const vals = expandRange(s, e)
        .map((r) => getRawOrEvaluated(r).trim())
        .filter(Boolean);
      vals.sort((a, b) => {
        const na = Number(a.replace(',', '.'));
        const nb = Number(b.replace(',', '.'));
        const cmp = Number.isFinite(na) && Number.isFinite(nb) ? na - nb : a.localeCompare(b, 'ru');
        return order < 0 ? -cmp : cmp;
      });
      return vals.join(', ');
    }
  }

  const filterMatch = /^FILTER\s*\((.+)\)$/i.exec(formula);
  if (filterMatch) {
    const p = splitTopLevelArgs(filterMatch[1]);
    if (p.length >= 3 && p[0].includes(':') && p[1].includes(':')) {
      const [s1, e1] = p[0].split(':');
      const [s2, e2] = p[1].split(':');
      const valRefs = expandRange(s1, e1);
      const critRefs = expandRange(s2, e2);
      const criterion = p[2];
      const out: string[] = [];
      for (let i = 0; i < Math.min(valRefs.length, critRefs.length); i += 1) {
        const cv = getRawOrEvaluated(critRefs[i]);
        if (cv !== '' && matchesCriterion(cv, criterion)) {
          out.push(getRawOrEvaluated(valRefs[i]));
        }
      }
      return out.length > 0 ? out.join(', ') : p[3] ? resolveStringArg(p[3]) : '#CALC!';
    }
  }

  const addressMatch = /^ADDRESS\s*\((.+)\)$/i.exec(formula);
  if (addressMatch) {
    const p = splitTopLevelArgs(addressMatch[1]);
    if (p.length >= 2) {
      const row = Math.trunc(resolveNumArg(p[0]));
      const col = Math.trunc(resolveNumArg(p[1]));
      const absType = p[2] ? Math.trunc(resolveNumArg(p[2])) : 1;
      if (row < 1 || col < 1) return '#VALUE!';
      const colLet = colIndexToLetter(col - 1);
      if (absType === 4) return `${colLet}${row}`;
      if (absType === 3) return `$${colLet}${row}`;
      if (absType === 2) return `${colLet}$${row}`;
      return `$${colLet}$${row}`;
    }
  }

  const indirectMatch = /^INDIRECT\s*\((.+)\)$/i.exec(formula);
  if (indirectMatch) {
    const targetRef = resolveStringArg(indirectMatch[1]).replace(/\$/g, '').trim().toUpperCase();
    return /^[A-Z]+\d+$/.test(targetRef) ? getRawOrEvaluated(targetRef) : '#REF!';
  }

  const offsetMatch = /^OFFSET\s*\((.+)\)$/i.exec(formula);
  if (offsetMatch) {
    const p = splitTopLevelArgs(offsetMatch[1]);
    if (p.length >= 3) {
      const base = parseCellRef(p[0].trim());
      if (!base) return '#REF!';
      const nr = base.row + Math.trunc(resolveNumArg(p[1]));
      const nc = base.col + Math.trunc(resolveNumArg(p[2]));
      if (nr < 1 || nc < 0) return '#REF!';
      return getRawOrEvaluated(`${colIndexToLetter(nc)}${nr}`);
    }
  }

  const textSplitFnMatch = /^TEXTSPLIT\s*\((.+)\)$/i.exec(formula);
  if (textSplitFnMatch) {
    const p = splitTopLevelArgs(textSplitFnMatch[1]);
    if (p.length >= 2) {
      const parts = resolveStringArg(p[0]).split(resolveStringArg(p[1]));
      if (p[2]) {
        const idx = Math.trunc(resolveNumArg(p[2])) - 1;
        return parts[idx] ?? '#N/A';
      }
      return parts.join(', ');
    }
  }

  const arrToTextMatch = /^ARRAYTOTEXT\s*\((.+)\)$/i.exec(formula);
  if (arrToTextMatch) {
    const arg = arrToTextMatch[1].trim();
    if (arg.includes(':')) {
      const [s, e] = arg.split(':');
      return expandRange(s, e)
        .map((r) => getRawOrEvaluated(r))
        .filter((v) => v !== '')
        .join(', ');
    }
    return resolveStringArg(arg);
  }

  const baseConvStrMatch = /^(BIN2HEX|HEX2BIN|BIN2OCT|OCT2BIN|HEX2OCT|OCT2HEX)\s*\((.+)\)$/i.exec(formula);
  if (baseConvStrMatch) {
    const fn = baseConvStrMatch[1].toUpperCase();
    const s = resolveStringArg(baseConvStrMatch[2]).trim();
    const fromBase = fn.startsWith('BIN') ? 2 : fn.startsWith('HEX') ? 16 : 8;
    const toBase = fn.endsWith('BIN') ? 2 : fn.endsWith('HEX') ? 16 : 8;
    const n = parseInt(s, fromBase);
    return Number.isFinite(n) ? n.toString(toBase).toUpperCase() : '#NUM!';
  }

  const complexMatch = /^COMPLEX\s*\((.+)\)$/i.exec(formula);
  if (complexMatch) {
    const p = splitTopLevelArgs(complexMatch[1]);
    if (p.length >= 2) {
      const re = resolveNumArg(p[0]);
      const im = resolveNumArg(p[1]);
      return Number.isFinite(re) && Number.isFinite(im) ? formatComplexStr(re, im) : '#VALUE!';
    }
  }

  const imConjMatch = /^IMCONJUGATE\s*\((.+)\)$/i.exec(formula);
  if (imConjMatch) {
    const z = parseComplexStr(resolveStringArg(imConjMatch[1]));
    return z ? formatComplexStr(z.re, -z.im) : '#NUM!';
  }

  // === EXCEL 365 LET, SEQUENCE, TAKE, DROP, VSTACK, HSTACK, TOCOL, CHOOSECOLS, CHOOSEROWS ===
  const letFnMatch = /^LET\s*\((.+)\)$/i.exec(formula);
  if (letFnMatch) {
    const p = splitTopLevelArgs(letFnMatch[1]);
    if (p.length >= 3 && p.length % 2 === 1) {
      const localVars: NamedRangesMap = { ...(namedRanges || {}) };
      for (let i = 0; i < p.length - 1; i += 2) {
        const varName = p[i].trim();
        const varVal = evaluateCellValue('__LET__', { ...grid, __LET__: `=${p[i + 1]}` }, new Set(nextVisited), localVars);
        localVars[varName] = Number.isFinite(Number(varVal)) ? varVal : `"${varVal}"`;
      }
      return evaluateCellValue('__LET__', { ...grid, __LET__: `=${p[p.length - 1]}` }, new Set(nextVisited), localVars);
    }
    return '#VALUE!';
  }

  const seqFnMatch = /^SEQUENCE\s*\((.+)\)$/i.exec(formula);
  if (seqFnMatch) {
    const p = splitTopLevelArgs(seqFnMatch[1]);
    const rowsN = Math.max(0, Math.min(50, Math.trunc(resolveNumArg(p[0] || '0'))));
    const colsN = p[1] ? Math.max(1, Math.min(20, Math.trunc(resolveNumArg(p[1])))) : 1;
    const startVal = p[2] ? resolveNumArg(p[2]) : 1;
    const stepVal = p[3] ? resolveNumArg(p[3]) : 1;
    const total = Math.min(50, rowsN * colsN);
    const out: string[] = [];
    for (let i = 0; i < total; i += 1) out.push(String(startVal + i * stepVal));
    return out.join(', ');
  }

  const takeDropFnMatch = /^(TAKE|DROP)\s*\((.+)\)$/i.exec(formula);
  if (takeDropFnMatch) {
    const fn = takeDropFnMatch[1].toUpperCase();
    const p = splitTopLevelArgs(takeDropFnMatch[2]);
    if (p.length >= 2 && p[0].includes(':')) {
      const [s, e] = p[0].split(':');
      const vals = expandRange(s, e).map((r) => getRawOrEvaluated(r)).filter((v) => v !== '');
      const n = Math.trunc(resolveNumArg(p[1]));
      if (fn === 'TAKE') {
        const sliced = n >= 0 ? vals.slice(0, n) : vals.slice(n);
        return sliced.join(', ');
      }
      const sliced = n >= 0 ? vals.slice(n) : vals.slice(0, Math.max(0, vals.length + n));
      return sliced.join(', ');
    }
    return '#VALUE!';
  }

  const stackFnMatch = /^(VSTACK|HSTACK|TOCOL|PHONETIC)\s*\((.+)\)$/i.exec(formula);
  if (stackFnMatch) {
    const fn = stackFnMatch[1].toUpperCase();
    const p = splitTopLevelArgs(stackFnMatch[2]);
    const vals: string[] = [];
    for (const part of p) {
      if (part.includes(':')) {
        const [s, e] = part.split(':');
        for (const r of expandRange(s, e)) {
          const v = getRawOrEvaluated(r);
          if (v !== '') vals.push(v);
        }
      } else {
        const v = resolveStringArg(part);
        if (v !== '') vals.push(v);
      }
    }
    return fn === 'PHONETIC' ? vals.join('') : fn === 'HSTACK' ? vals.join(' | ') : vals.join(', ');
  }

  const chooseSliceMatch = /^(CHOOSECOLS|CHOOSEROWS)\s*\((.+)\)$/i.exec(formula);
  if (chooseSliceMatch) {
    const fn = chooseSliceMatch[1].toUpperCase();
    const p = splitTopLevelArgs(chooseSliceMatch[2]);
    if (p.length >= 2 && p[0].includes(':')) {
      const [s, e] = p[0].split(':');
      const st = parseCellRef(s);
      const en = parseCellRef(e);
      if (st && en) {
        const minR = Math.min(st.row, en.row);
        const maxR = Math.max(st.row, en.row);
        const minC = Math.min(st.col, en.col);
        const maxC = Math.max(st.col, en.col);
        const idx = Math.trunc(resolveNumArg(p[1]));
        const out: string[] = [];
        if (fn === 'CHOOSECOLS') {
          const targetC = idx > 0 ? minC + idx - 1 : maxC + idx + 1;
          if (targetC < minC || targetC > maxC) return '#VALUE!';
          for (let r = minR; r <= maxR; r += 1) {
            const v = getRawOrEvaluated(`${colIndexToLetter(targetC)}${r}`);
            if (v !== '') out.push(v);
          }
        } else {
          const targetR = idx > 0 ? minR + idx - 1 : maxR + idx + 1;
          if (targetR < minR || targetR > maxR) return '#VALUE!';
          for (let c = minC; c <= maxC; c += 1) {
            const v = getRawOrEvaluated(`${colIndexToLetter(c)}${targetR}`);
            if (v !== '') out.push(v);
          }
        }
        return out.join(', ');
      }
    }
    return '#VALUE!';
  }

  // === COMPLEX ALGEBRA STRING OUTPUTS (IMSUM, IMSUB, IMPRODUCT, IMDIV, IMPOWER, IMSQRT, IMEXP, IMLN, IMSIN, IMCOS) ===
  const complexOpsMatch = /^(IMSUM|IMSUB|IMPRODUCT|IMDIV|IMPOWER|IMSQRT|IMEXP|IMLN|IMSIN|IMCOS)\s*\((.+)\)$/i.exec(formula);
  if (complexOpsMatch) {
    const fn = complexOpsMatch[1].toUpperCase();
    const p = splitTopLevelArgs(complexOpsMatch[2]);
    if (fn === 'IMSUM' || fn === 'IMPRODUCT') {
      let accRe = fn === 'IMSUM' ? 0 : 1;
      let accIm = 0;
      for (const arg of p) {
        const z = parseComplexStr(resolveStringArg(arg));
        if (!z) return '#NUM!';
        if (fn === 'IMSUM') {
          accRe += z.re;
          accIm += z.im;
        } else {
          const nextRe = accRe * z.re - accIm * z.im;
          const nextIm = accRe * z.im + accIm * z.re;
          accRe = nextRe;
          accIm = nextIm;
        }
      }
      return formatComplexStr(accRe, accIm);
    }
    const z1 = parseComplexStr(resolveStringArg(p[0] || ''));
    if (!z1) return '#NUM!';
    if (fn === 'IMSUB' && p.length >= 2) {
      const z2 = parseComplexStr(resolveStringArg(p[1]));
      return z2 ? formatComplexStr(z1.re - z2.re, z1.im - z2.im) : '#NUM!';
    }
    if (fn === 'IMDIV' && p.length >= 2) {
      const z2 = parseComplexStr(resolveStringArg(p[1]));
      if (!z2) return '#NUM!';
      const denom = z2.re * z2.re + z2.im * z2.im;
      if (denom === 0) return '#DIV/0!';
      return formatComplexStr((z1.re * z2.re + z1.im * z2.im) / denom, (z1.im * z2.re - z1.re * z2.im) / denom);
    }
    if (fn === 'IMPOWER' && p.length >= 2) {
      const n = resolveNumArg(p[1]);
      const r = Math.hypot(z1.re, z1.im);
      const theta = Math.atan2(z1.im, z1.re);
      const rn = r ** n;
      return formatComplexStr(rn * Math.cos(n * theta), rn * Math.sin(n * theta));
    }
    if (fn === 'IMSQRT') {
      const r = Math.hypot(z1.re, z1.im);
      const theta = Math.atan2(z1.im, z1.re);
      const sr = Math.sqrt(r);
      return formatComplexStr(sr * Math.cos(theta / 2), sr * Math.sin(theta / 2));
    }
    if (fn === 'IMEXP') {
      const er = Math.exp(z1.re);
      return formatComplexStr(er * Math.cos(z1.im), er * Math.sin(z1.im));
    }
    if (fn === 'IMLN') {
      const r = Math.hypot(z1.re, z1.im);
      if (r === 0) return '#NUM!';
      return formatComplexStr(Math.log(r), Math.atan2(z1.im, z1.re));
    }
    if (fn === 'IMSIN') {
      return formatComplexStr(Math.sin(z1.re) * Math.cosh(z1.im), Math.cos(z1.re) * Math.sinh(z1.im));
    }
    if (fn === 'IMCOS') {
      return formatComplexStr(Math.cos(z1.re) * Math.cosh(z1.im), -Math.sin(z1.re) * Math.sinh(z1.im));
    }
  }

  // === EXTENDED TEXT FORMATTING (ENCODEURL, FIXED, DOLLAR, T) ===
  const textExtFmtMatch = /^(ENCODEURL|FIXED|DOLLAR|T)\s*\((.+)\)$/i.exec(formula);
  if (textExtFmtMatch) {
    const fn = textExtFmtMatch[1].toUpperCase();
    const p = splitTopLevelArgs(textExtFmtMatch[2]);
    if (fn === 'ENCODEURL') return encodeURIComponent(resolveStringArg(p[0] || ''));
    if (fn === 'T') {
      const rawArg = (p[0] || '').trim();
      const val = /^\$?[A-Z]+\$?\d+$/i.test(rawArg) ? getRawOrEvaluated(rawArg) : resolveStringArg(rawArg);
      const n = Number(val.replace(',', '.'));
      return val !== '' && !Number.isFinite(n) ? val : '';
    }
    const num = resolveNumArg(p[0] || '0');
    const dec = p[1] !== undefined ? Math.max(0, Math.min(8, Math.trunc(resolveNumArg(p[1])))) : 2;
    if (!Number.isFinite(num)) return '#VALUE!';
    if (fn === 'FIXED') {
      const noCommas = p[2] ? /^true|1|истина$/i.test(p[2].trim()) : false;
      return noCommas
        ? num.toFixed(dec)
        : num.toLocaleString('ru-RU', { minimumFractionDigits: dec, maximumFractionDigits: dec });
    }
    return `${num.toLocaleString('ru-RU', { minimumFractionDigits: dec, maximumFractionDigits: dec })} ₽`;
  }

  // === INFORMATION FUNCTIONS ===
  const infoMatch = /^(ISBLANK|ISNUMBER|ISTEXT|ISNONTEXT|ISERROR|ISNA|ISLOGICAL|ISEVEN|ISODD|TYPE|N)\s*\((.+)\)$/i.exec(
    formula
  );
  if (infoMatch) {
    const fn = infoMatch[1].toUpperCase();
    const arg = infoMatch[2].trim();
    if (fn === 'ISBLANK') {
      if (/^\$?[A-Z]+\$?\d+$/i.test(arg)) {
        return (grid[arg.replace(/\$/g, '').toUpperCase()] ?? '').trim() === '' ? 'TRUE' : 'FALSE';
      }
      return resolveStringArg(arg).trim() === '' ? 'TRUE' : 'FALSE';
    }
    const evaluated = /^\$?[A-Z]+\$?\d+$/i.test(arg) ? getRawOrEvaluated(arg) : evalSub(arg);
    if (fn === 'ISERROR') return evaluated.startsWith('#') ? 'TRUE' : 'FALSE';
    if (fn === 'ISNA') return evaluated === '#N/A' ? 'TRUE' : 'FALSE';
    if (fn === 'ISLOGICAL') return /^(TRUE|FALSE)$/i.test(evaluated.trim()) ? 'TRUE' : 'FALSE';
    const numVal = Number(evaluated.replace(',', '.'));
    const isNum = evaluated.trim() !== '' && Number.isFinite(numVal);
    if (fn === 'ISNUMBER') return isNum ? 'TRUE' : 'FALSE';
    const isTxt = !isNum && !evaluated.startsWith('#') && evaluated !== '' && !/^(TRUE|FALSE)$/i.test(evaluated.trim());
    if (fn === 'ISTEXT') return isTxt ? 'TRUE' : 'FALSE';
    if (fn === 'ISNONTEXT') return !isTxt ? 'TRUE' : 'FALSE';
    if (fn === 'TYPE') {
      if (evaluated.startsWith('#')) return '16';
      if (/^(TRUE|FALSE)$/i.test(evaluated.trim())) return '4';
      if (isNum) return '1';
      return '2';
    }
    if (fn === 'N') {
      if (isNum) return String(numVal);
      if (/^TRUE$/i.test(evaluated.trim())) return '1';
      return '0';
    }
    if (fn === 'ISEVEN') return isNum ? (Math.trunc(numVal) % 2 === 0 ? 'TRUE' : 'FALSE') : '#VALUE!';
    if (fn === 'ISODD') return isNum ? (Math.abs(Math.trunc(numVal)) % 2 === 1 ? 'TRUE' : 'FALSE') : '#VALUE!';
  }

  // === EXACT(str1, str2) ===
  const exactMatch = /^EXACT\s*\((.+)\)$/i.exec(formula);
  if (exactMatch) {
    const p = splitTopLevelArgs(exactMatch[1]);
    if (p.length >= 2) {
      return resolveStringArg(p[0]) === resolveStringArg(p[1]) ? 'TRUE' : 'FALSE';
    }
  }

  // === LOGICAL FUNCTIONS (AND, OR, XOR, NOT, IFERROR, IFNA, IFS, SWITCH, CHOOSE) ===
  if (/^(AND|OR|XOR|NOT)\s*\((.+)\)$/i.test(formula)) {
    return evalBooleanCond(formula) ? 'TRUE' : 'FALSE';
  }

  const ifErrorMatch = /^(IFERROR|IFNA)\s*\((.+)\)$/i.exec(formula);
  if (ifErrorMatch) {
    const fn = ifErrorMatch[1].toUpperCase();
    const parts = splitTopLevelArgs(ifErrorMatch[2]);
    if (parts.length >= 2) {
      const inner = evalSub(parts[0]);
      if (fn === 'IFERROR' && inner.startsWith('#')) return resolveStringArg(parts[1]);
      if (fn === 'IFNA' && inner === '#N/A') return resolveStringArg(parts[1]);
      return inner;
    }
  }

  const ifsMatch = /^IFS\s*\((.+)\)$/i.exec(formula);
  if (ifsMatch) {
    const parts = splitTopLevelArgs(ifsMatch[1]);
    for (let i = 0; i + 1 < parts.length; i += 2) {
      if (evalBooleanCond(parts[i])) {
        return resolveStringArg(parts[i + 1]);
      }
    }
    return '#N/A';
  }

  const switchMatch = /^SWITCH\s*\((.+)\)$/i.exec(formula);
  if (switchMatch) {
    const parts = splitTopLevelArgs(switchMatch[1]);
    if (parts.length >= 3) {
      const target = resolveStringArg(parts[0]).trim().toLowerCase();
      let i = 1;
      while (i + 1 < parts.length) {
        const candidate = resolveStringArg(parts[i]).trim().toLowerCase();
        if (candidate === target) return resolveStringArg(parts[i + 1]);
        i += 2;
      }
      if (parts.length % 2 === 0) return resolveStringArg(parts[parts.length - 1]);
      return '#N/A';
    }
  }

  const chooseMatch = /^CHOOSE\s*\((.+)\)$/i.exec(formula);
  if (chooseMatch) {
    const parts = splitTopLevelArgs(chooseMatch[1]);
    const idx = Math.trunc(resolveNumArg(parts[0] || '0'));
    if (idx >= 1 && idx < parts.length) {
      return resolveStringArg(parts[idx]);
    }
    return '#VALUE!';
  }

  // === LOOKUP FUNCTIONS (XLOOKUP, INDEX, VLOOKUP, HLOOKUP) ===
  const xlookupMatch = /^XLOOKUP\s*\((.+)\)$/i.exec(formula);
  if (xlookupMatch) {
    const parts = splitTopLevelArgs(xlookupMatch[1]);
    if (parts.length >= 3 && parts[1].includes(':') && parts[2].includes(':')) {
      const needle = resolveStringArg(parts[0]).trim().toLowerCase();
      const [ls, le] = parts[1].split(':');
      const [rs, re] = parts[2].split(':');
      const lookupRefs = expandRange(ls, le);
      const returnRefs = expandRange(rs, re);
      for (let i = 0; i < lookupRefs.length; i += 1) {
        if (getRawOrEvaluated(lookupRefs[i]).trim().toLowerCase() === needle) {
          return returnRefs[i] ? getRawOrEvaluated(returnRefs[i]) : '#N/A';
        }
      }
      return parts[3] ? resolveStringArg(parts[3]) : '#N/A';
    }
    return '#ERR!';
  }

  const indexMatch = /^INDEX\s*\((.+)\)$/i.exec(formula);
  if (indexMatch) {
    const parts = splitTopLevelArgs(indexMatch[1]);
    if (parts.length >= 2 && parts[0].includes(':')) {
      const [sRef, eRef] = parts[0].split(':');
      const start = parseCellRef(sRef);
      const end = parseCellRef(eRef);
      const rowOffset = Math.round(resolveNumArg(parts[1]));
      const colOffset = parts[2] ? Math.round(resolveNumArg(parts[2])) : 1;
      if (start && end && rowOffset >= 1 && colOffset >= 1) {
        const targetRow = Math.min(start.row, end.row) + (rowOffset - 1);
        const targetCol = Math.min(start.col, end.col) + (colOffset - 1);
        if (targetRow <= Math.max(start.row, end.row) && targetCol <= Math.max(start.col, end.col)) {
          return getRawOrEvaluated(`${colIndexToLetter(targetCol)}${targetRow}`);
        }
      }
    }
    return '#REF!';
  }

  const vlookupMatch = /^VLOOKUP\s*\((.+)\)$/i.exec(formula);
  if (vlookupMatch) {
    const parts = splitTopLevelArgs(vlookupMatch[1]);
    if (parts.length >= 3 && parts[1].includes(':')) {
      const needle = resolveStringArg(parts[0]).toLowerCase();
      const [startRef, endRef] = parts[1].split(':');
      const start = parseCellRef(startRef);
      const end = parseCellRef(endRef);
      const colIdx = Math.round(resolveNumArg(parts[2]));
      if (start && end && Number.isFinite(colIdx) && colIdx >= 1) {
        const minCol = Math.min(start.col, end.col);
        const minRow = Math.min(start.row, end.row);
        const maxRow = Math.max(start.row, end.row);
        const targetCol = minCol + (colIdx - 1);
        for (let r = minRow; r <= maxRow; r += 1) {
          const keyRef = `${colIndexToLetter(minCol)}${r}`;
          if (getRawOrEvaluated(keyRef).trim().toLowerCase() === needle) {
            return getRawOrEvaluated(`${colIndexToLetter(targetCol)}${r}`);
          }
        }
        return '#N/A';
      }
    }
    return '#ERR!';
  }

  const hlookupMatch = /^HLOOKUP\s*\((.+)\)$/i.exec(formula);
  if (hlookupMatch) {
    const parts = splitTopLevelArgs(hlookupMatch[1]);
    if (parts.length >= 3 && parts[1].includes(':')) {
      const needle = resolveStringArg(parts[0]).toLowerCase();
      const [startRef, endRef] = parts[1].split(':');
      const start = parseCellRef(startRef);
      const end = parseCellRef(endRef);
      const rowIdx = Math.round(resolveNumArg(parts[2]));
      if (start && end && Number.isFinite(rowIdx) && rowIdx >= 1) {
        const minCol = Math.min(start.col, end.col);
        const maxCol = Math.max(start.col, end.col);
        const minRow = Math.min(start.row, end.row);
        const targetRow = minRow + (rowIdx - 1);
        for (let c = minCol; c <= maxCol; c += 1) {
          const keyRef = `${colIndexToLetter(c)}${minRow}`;
          if (getRawOrEvaluated(keyRef).trim().toLowerCase() === needle) {
            return getRawOrEvaluated(`${colIndexToLetter(c)}${targetRow}`);
          }
        }
        return '#N/A';
      }
    }
    return '#ERR!';
  }

  // === STRING FUNCTIONS ===
  const textJoinMatch = /^TEXTJOIN\s*\((.+)\)$/i.exec(formula);
  if (textJoinMatch) {
    const parts = splitTopLevelArgs(textJoinMatch[1]);
    if (parts.length >= 3) {
      const delim = resolveStringArg(parts[0]);
      const ignoreEmpty = !/^FALSE$/i.test(parts[1].trim());
      const tokens: string[] = [];
      for (const arg of parts.slice(2)) {
        if (arg.includes(':')) {
          const [s, e] = arg.split(':');
          for (const ref of expandRange(s, e)) {
            const val = getRawOrEvaluated(ref);
            if (!ignoreEmpty || val.trim() !== '') tokens.push(val);
          }
        } else {
          const val = resolveStringArg(arg);
          if (!ignoreEmpty || val.trim() !== '') tokens.push(val);
        }
      }
      return tokens.join(delim);
    }
  }

  const substMatch = /^SUBSTITUTE\s*\((.+)\)$/i.exec(formula);
  if (substMatch) {
    const parts = splitTopLevelArgs(substMatch[1]);
    if (parts.length >= 3) {
      const src = resolveStringArg(parts[0]);
      const oldTxt = resolveStringArg(parts[1]);
      const newTxt = resolveStringArg(parts[2]);
      return oldTxt ? src.split(oldTxt).join(newTxt) : src;
    }
  }

  const replaceMatch = /^REPLACE\s*\((.+)\)$/i.exec(formula);
  if (replaceMatch) {
    const parts = splitTopLevelArgs(replaceMatch[1]);
    if (parts.length >= 4) {
      const src = resolveStringArg(parts[0]);
      const startPos = Math.max(1, Math.trunc(resolveNumArg(parts[1]))) - 1;
      const numChars = Math.max(0, Math.trunc(resolveNumArg(parts[2])));
      const newTxt = resolveStringArg(parts[3]);
      return src.slice(0, startPos) + newTxt + src.slice(startPos + numChars);
    }
  }

  const reptMatch = /^REPT\s*\((.+)\)$/i.exec(formula);
  if (reptMatch) {
    const parts = splitTopLevelArgs(reptMatch[1]);
    if (parts.length >= 2) {
      const txt = resolveStringArg(parts[0]);
      const times = Math.max(0, Math.min(200, Math.trunc(resolveNumArg(parts[1]))));
      return txt.repeat(times);
    }
  }

  const charMatch = /^CHAR\s*\((.+)\)$/i.exec(formula);
  if (charMatch) {
    const code = Math.trunc(resolveNumArg(charMatch[1]));
    return Number.isFinite(code) && code >= 0 && code <= 65535 ? String.fromCharCode(code) : '#VALUE!';
  }

  const textFmtMatch = /^TEXT\s*\((.+)\)$/i.exec(formula);
  if (textFmtMatch) {
    const parts = splitTopLevelArgs(textFmtMatch[1]);
    if (parts.length >= 2) {
      const num = resolveNumArg(parts[0]);
      const fmt = resolveStringArg(parts[1]);
      if (!Number.isFinite(num)) return '#VALUE!';
      if (fmt.includes('%')) {
        const decimals = (fmt.split('.')[1] || '').replace(/[^0#]/g, '').length;
        return `${(num * 100).toFixed(decimals)}%`;
      }
      const decimals = (fmt.split('.')[1] || '').replace(/[^0#]/g, '').length;
      if (fmt.includes(',') || fmt.includes(' ')) {
        return num.toLocaleString('ru-RU', {
          minimumFractionDigits: decimals,
          maximumFractionDigits: decimals,
        });
      }
      return num.toFixed(decimals);
    }
  }

  const concatMatch = /^(?:CONCAT|CONCATENATE)\s*\((.+)\)$/i.exec(formula);
  if (concatMatch) {
    return splitTopLevelArgs(concatMatch[1]).map(resolveStringArg).join('');
  }

  const singleStrMatch = /^(UPPER|LOWER|PROPER|TRIM|CLEAN)\s*\((.+)\)$/i.exec(formula);
  if (singleStrMatch) {
    const fn = singleStrMatch[1].toUpperCase();
    const text = resolveStringArg(singleStrMatch[2]);
    if (fn === 'UPPER') return text.toUpperCase();
    if (fn === 'LOWER') return text.toLowerCase();
    if (fn === 'TRIM') return text.replace(/\s+/g, ' ').trim();
    if (fn === 'CLEAN') return text.replace(/[\x00-\x1F\x7F]/g, '');
    if (fn === 'PROPER') {
      return text.replace(/(^|\s)([a-zа-яё])/gi, (_m, p1: string, p2: string) => `${p1}${p2.toUpperCase()}`);
    }
  }

  const sliceStrMatch = /^(LEFT|RIGHT|MID)\s*\((.+)\)$/i.exec(formula);
  if (sliceStrMatch) {
    const fn = sliceStrMatch[1].toUpperCase();
    const parts = splitTopLevelArgs(sliceStrMatch[2]);
    const text = resolveStringArg(parts[0] || '');
    if (fn === 'LEFT') {
      const n = Math.max(0, Math.trunc(resolveNumArg(parts[1] || '1')));
      return text.slice(0, n);
    }
    if (fn === 'RIGHT') {
      const n = Math.max(0, Math.trunc(resolveNumArg(parts[1] || '1')));
      return n === 0 ? '' : text.slice(-n);
    }
    if (fn === 'MID') {
      const startPos = Math.max(1, Math.trunc(resolveNumArg(parts[1] || '1'))) - 1;
      const len = Math.max(0, Math.trunc(resolveNumArg(parts[2] || '0')));
      return text.slice(startPos, startPos + len);
    }
  }

  // === INLINE NUMERIC ENGINE (Constants, Text->Num, Dates, Lookup, Financial, Stats, Math/Trig) ===
  let expr = formula
    .replace(/\bPI\s*\(\s*\)/gi, String(Math.PI))
    .replace(/\bRAND\s*\(\s*\)/gi, () => String(Math.random()));

  // RANDBETWEEN(min, max)
  expr = expr.replace(/\bRANDBETWEEN\s*\(([^()]+)\)/gi, (_m, argsRaw: string) => {
    const p = splitTopLevelArgs(argsRaw);
    if (p.length < 2) return 'NaN';
    const lo = Math.ceil(resolveNumArg(p[0]));
    const hi = Math.floor(resolveNumArg(p[1]));
    if (!Number.isFinite(lo) || !Number.isFinite(hi) || hi < lo) return 'NaN';
    return String(Math.floor(Math.random() * (hi - lo + 1)) + lo);
  });

  // ROWS / COLUMNS / COUNTBLANK
  expr = expr.replace(/\b(ROWS|COLUMNS|COUNTBLANK)\s*\(([^()]+)\)/gi, (_m, fnRaw: string, argRaw: string) => {
    const fn = fnRaw.toUpperCase();
    const t = argRaw.trim();
    if (!t.includes(':')) return fn === 'COUNTBLANK' ? ((grid[t.toUpperCase()] ?? '').trim() === '' ? '1' : '0') : '1';
    const [s, e] = t.split(':');
    const st = parseCellRef(s);
    const en = parseCellRef(e);
    if (!st || !en) return 'NaN';
    if (fn === 'ROWS') return String(Math.abs(en.row - st.row) + 1);
    if (fn === 'COLUMNS') return String(Math.abs(en.col - st.col) + 1);
    const blanks = expandRange(s, e).filter((r) => (grid[r] ?? '').trim() === '').length;
    return String(blanks);
  });

  // Date numeric functions: YEAR, MONTH, DAY, WEEKDAY, WEEKNUM, DAYS, DATEDIF, NETWORKDAYS
  expr = expr.replace(/\b(YEAR|MONTH|DAY|WEEKDAY|WEEKNUM)\s*\(([^()]+)\)/gi, (_m, fnRaw: string, argsRaw: string) => {
    const fn = fnRaw.toUpperCase();
    const p = splitTopLevelArgs(argsRaw);
    const d = parseExcelDate(resolveStringArg(p[0] || ''));
    if (!d) return 'NaN';
    if (fn === 'YEAR') return String(d.getFullYear());
    if (fn === 'MONTH') return String(d.getMonth() + 1);
    if (fn === 'DAY') return String(d.getDate());
    if (fn === 'WEEKDAY') {
      const mode = p[1] ? Math.trunc(resolveNumArg(p[1])) : 1;
      const jsDay = d.getDay(); // 0=Sun..6=Sat
      return mode === 2 ? String(jsDay === 0 ? 7 : jsDay) : String(jsDay + 1);
    }
    const startOfYear = new Date(d.getFullYear(), 0, 1);
    const dayOfYear = Math.floor((d.getTime() - startOfYear.getTime()) / 86400000) + 1;
    return String(Math.ceil((dayOfYear + startOfYear.getDay()) / 7));
  });

  expr = expr.replace(/\b(DAYS|DATEDIF|NETWORKDAYS)\s*\(([^()]+)\)/gi, (_m, fnRaw: string, argsRaw: string) => {
    const fn = fnRaw.toUpperCase();
    const p = splitTopLevelArgs(argsRaw);
    if (p.length < 2) return 'NaN';
    if (fn === 'DAYS') {
      const endD = parseExcelDate(resolveStringArg(p[0]));
      const startD = parseExcelDate(resolveStringArg(p[1]));
      if (!endD || !startD) return 'NaN';
      return String(Math.round((endD.getTime() - startD.getTime()) / 86400000));
    }
    const startD = parseExcelDate(resolveStringArg(p[0]));
    const endD = parseExcelDate(resolveStringArg(p[1]));
    if (!startD || !endD) return 'NaN';
    if (fn === 'DATEDIF') {
      const unit = resolveStringArg(p[2] || 'D').toUpperCase();
      if (unit === 'Y') return String(endD.getFullYear() - startD.getFullYear());
      if (unit === 'M') {
        return String(
          (endD.getFullYear() - startD.getFullYear()) * 12 + (endD.getMonth() - startD.getMonth())
        );
      }
      return String(Math.round((endD.getTime() - startD.getTime()) / 86400000));
    }
    // NETWORKDAYS (Mon-Fri inclusive)
    const dir = endD >= startD ? 1 : -1;
    const cur = new Date(dir === 1 ? startD : endD);
    const target = dir === 1 ? endD : startD;
    let workdays = 0;
    let guard = 0;
    while (cur <= target && guard < 20000) {
      const dow = cur.getDay();
      if (dow !== 0 && dow !== 6) workdays += 1;
      cur.setDate(cur.getDate() + 1);
      guard += 1;
    }
    return String(workdays * dir);
  });

  // Text -> Number: LEN, CODE, VALUE, FIND, SEARCH
  expr = expr.replace(/\bLEN\s*\(([^()]+)\)/gi, (_m, argRaw: string) => String(resolveStringArg(argRaw).length));
  expr = expr.replace(/\bCODE\s*\(([^()]+)\)/gi, (_m, argRaw: string) => {
    const s = resolveStringArg(argRaw);
    return s.length > 0 ? String(s.charCodeAt(0)) : 'NaN';
  });
  expr = expr.replace(/\bVALUE\s*\(([^()]+)\)/gi, (_m, argRaw: string) => {
    const cleaned = resolveStringArg(argRaw).replace(/\s+/g, '').replace(',', '.');
    const n = Number(cleaned);
    return Number.isFinite(n) ? String(n) : 'NaN';
  });
  expr = expr.replace(/\b(FIND|SEARCH)\s*\(([^()]+)\)/gi, (_m, fnRaw: string, argsRaw: string) => {
    const parts = splitTopLevelArgs(argsRaw);
    if (parts.length < 2) return 'NaN';
    const isInsensitive = fnRaw.toUpperCase() === 'SEARCH';
    const needle = isInsensitive ? resolveStringArg(parts[0]).toLowerCase() : resolveStringArg(parts[0]);
    const haystack = isInsensitive ? resolveStringArg(parts[1]).toLowerCase() : resolveStringArg(parts[1]);
    const startAt = parts[2] ? Math.max(1, Number(parts[2]) || 1) - 1 : 0;
    const pos = haystack.indexOf(needle, startAt);
    return pos >= 0 ? String(pos + 1) : 'NaN';
  });

  expr = expr.replace(/\bMATCH\s*\(([^()]+)\)/gi, (_m, argsRaw: string) => {
    const parts = splitTopLevelArgs(argsRaw);
    if (parts.length < 2 || !parts[1].includes(':')) return 'NaN';
    const needle = resolveStringArg(parts[0]).trim().toLowerCase();
    const [s, e] = parts[1].split(':');
    const refs = expandRange(s, e);
    for (let i = 0; i < refs.length; i += 1) {
      if (getRawOrEvaluated(refs[i]).trim().toLowerCase() === needle) return String(i + 1);
    }
    return 'NaN';
  });

  // === FINANCIAL FUNCTIONS (PMT, FV, PV, NPV, IRR, NPER, RATE, IPMT, PPMT, SLN, DB, EFFECT, NOMINAL) ===
  expr = expr.replace(/\bPMT\s*\(([^()]+)\)/gi, (_m, argsRaw: string) => {
    const parts = splitTopLevelArgs(argsRaw);
    if (parts.length < 3) return 'NaN';
    const rate = resolveNumArg(parts[0]);
    const nper = resolveNumArg(parts[1]);
    const pv = resolveNumArg(parts[2]);
    if (!Number.isFinite(rate) || !Number.isFinite(nper) || !Number.isFinite(pv) || nper === 0) return 'NaN';
    if (rate === 0) return String(-pv / nper);
    const pvif = (1 + rate) ** nper;
    return String((-rate * pv * pvif) / (pvif - 1));
  });

  expr = expr.replace(/\bFV\s*\(([^()]+)\)/gi, (_m, argsRaw: string) => {
    const parts = splitTopLevelArgs(argsRaw);
    if (parts.length < 3) return 'NaN';
    const rate = resolveNumArg(parts[0]);
    const nper = resolveNumArg(parts[1]);
    const pmt = resolveNumArg(parts[2]);
    const pv = parts[3] ? resolveNumArg(parts[3]) : 0;
    if (!Number.isFinite(rate) || !Number.isFinite(nper) || !Number.isFinite(pmt) || !Number.isFinite(pv)) return 'NaN';
    if (rate === 0) return String(-(pv + pmt * nper));
    const factor = (1 + rate) ** nper;
    return String(-(pv * factor + pmt * ((factor - 1) / rate)));
  });

  expr = expr.replace(/\bPV\s*\(([^()]+)\)/gi, (_m, argsRaw: string) => {
    const parts = splitTopLevelArgs(argsRaw);
    if (parts.length < 3) return 'NaN';
    const rate = resolveNumArg(parts[0]);
    const nper = resolveNumArg(parts[1]);
    const pmt = resolveNumArg(parts[2]);
    const fv = parts[3] ? resolveNumArg(parts[3]) : 0;
    if (!Number.isFinite(rate) || !Number.isFinite(nper) || !Number.isFinite(pmt) || !Number.isFinite(fv)) return 'NaN';
    if (rate === 0) return String(-(pmt * nper + fv));
    const factor = (1 + rate) ** nper;
    return String(-(pmt * ((factor - 1) / rate) + fv) / factor);
  });

  expr = expr.replace(/\bNPV\s*\(([^()]+)\)/gi, (_m, argsRaw: string) => {
    const parts = splitTopLevelArgs(argsRaw);
    if (parts.length < 2) return 'NaN';
    const rate = resolveNumArg(parts[0]);
    if (!Number.isFinite(rate) || rate <= -1) return 'NaN';
    const cashflows = collectNumericArgs(parts.slice(1));
    let npv = 0;
    cashflows.forEach((cf, idx) => {
      npv += cf / (1 + rate) ** (idx + 1);
    });
    return String(npv);
  });

  expr = expr.replace(/\bIRR\s*\(([^()]+)\)/gi, (_m, argsRaw: string) => {
    const cashflows = collectNumericArgs(splitTopLevelArgs(argsRaw));
    const irr = computeIrr(cashflows);
    return Number.isFinite(irr) ? String(irr) : 'NaN';
  });

  expr = expr.replace(/\bNPER\s*\(([^()]+)\)/gi, (_m, argsRaw: string) => {
    const p = splitTopLevelArgs(argsRaw);
    if (p.length < 3) return 'NaN';
    const rate = resolveNumArg(p[0]);
    const pmt = resolveNumArg(p[1]);
    const pv = resolveNumArg(p[2]);
    const fv = p[3] ? resolveNumArg(p[3]) : 0;
    if (rate === 0) return pmt === 0 ? 'NaN' : String(-(pv + fv) / pmt);
    const num = pmt - fv * rate;
    const den = pmt + pv * rate;
    if (num / den <= 0) return 'NaN';
    return String(Math.log(num / den) / Math.log(1 + rate));
  });

  expr = expr.replace(/\bRATE\s*\(([^()]+)\)/gi, (_m, argsRaw: string) => {
    const p = splitTopLevelArgs(argsRaw);
    if (p.length < 3) return 'NaN';
    const r = computeRate(resolveNumArg(p[0]), resolveNumArg(p[1]), resolveNumArg(p[2]), p[3] ? resolveNumArg(p[3]) : 0);
    return Number.isFinite(r) ? String(r) : 'NaN';
  });

  expr = expr.replace(/\b(IPMT|PPMT)\s*\(([^()]+)\)/gi, (_m, fnRaw: string, argsRaw: string) => {
    const fn = fnRaw.toUpperCase();
    const p = splitTopLevelArgs(argsRaw);
    if (p.length < 4) return 'NaN';
    const rate = resolveNumArg(p[0]);
    const per = resolveNumArg(p[1]);
    const nper = resolveNumArg(p[2]);
    const pv = resolveNumArg(p[3]);
    if (per < 1 || per > nper || rate === 0) return 'NaN';
    const pvif = (1 + rate) ** nper;
    const pmt = (-rate * pv * pvif) / (pvif - 1);
    const balBefore = pv * (1 + rate) ** (per - 1) + pmt * (((1 + rate) ** (per - 1) - 1) / rate);
    const ipmt = -balBefore * rate;
    return String(fn === 'IPMT' ? ipmt : pmt - ipmt);
  });

  expr = expr.replace(/\bSLN\s*\(([^()]+)\)/gi, (_m, argsRaw: string) => {
    const p = splitTopLevelArgs(argsRaw);
    if (p.length < 3) return 'NaN';
    const life = resolveNumArg(p[2]);
    return life === 0 ? 'NaN' : String((resolveNumArg(p[0]) - resolveNumArg(p[1])) / life);
  });

  expr = expr.replace(/\bDB\s*\(([^()]+)\)/gi, (_m, argsRaw: string) => {
    const p = splitTopLevelArgs(argsRaw);
    if (p.length < 4) return 'NaN';
    const cost = resolveNumArg(p[0]);
    const salvage = resolveNumArg(p[1]);
    const life = resolveNumArg(p[2]);
    const period = Math.trunc(resolveNumArg(p[3]));
    if (cost <= 0 || life <= 0 || period < 1) return 'NaN';
    const rate = Math.round((1 - (salvage / cost) ** (1 / life)) * 1000) / 1000;
    let totalDep = 0;
    let dep = 0;
    for (let t = 1; t <= period; t += 1) {
      dep = (cost - totalDep) * rate;
      totalDep += dep;
    }
    return String(dep);
  });

  expr = expr.replace(/\b(EFFECT|NOMINAL)\s*\(([^()]+)\)/gi, (_m, fnRaw: string, argsRaw: string) => {
    const fn = fnRaw.toUpperCase();
    const p = splitTopLevelArgs(argsRaw);
    if (p.length < 2) return 'NaN';
    const r = resolveNumArg(p[0]);
    const npery = Math.trunc(resolveNumArg(p[1]));
    if (npery < 1 || r <= 0) return 'NaN';
    return fn === 'EFFECT'
      ? String((1 + r / npery) ** npery - 1)
      : String(npery * ((1 + r) ** (1 / npery) - 1));
  });

  // === ADVANCED FINANCIAL FUNCTIONS (SYD, DDB, MIRR, XNPV, XIRR, CUMIPMT, CUMPRINC, FVSCHEDULE, PDURATION, RRI) ===
  expr = expr.replace(/\bSYD\s*\(([^()]+)\)/gi, (_m, argsRaw: string) => {
    const p = splitTopLevelArgs(argsRaw);
    if (p.length < 4) return 'NaN';
    const [cost, salv, life, per] = p.map(resolveNumArg);
    return life <= 0 ? 'NaN' : String(((cost - salv) * (life - per + 1) * 2) / (life * (life + 1)));
  });

  expr = expr.replace(/\bDDB\s*\(([^()]+)\)/gi, (_m, argsRaw: string) => {
    const p = splitTopLevelArgs(argsRaw);
    if (p.length < 4) return 'NaN';
    const cost = resolveNumArg(p[0]);
    const salv = resolveNumArg(p[1]);
    const life = resolveNumArg(p[2]);
    const per = Math.trunc(resolveNumArg(p[3]));
    const factor = p[4] ? resolveNumArg(p[4]) : 2;
    if (life <= 0 || per < 1) return 'NaN';
    let book = cost;
    let dep = 0;
    for (let t = 1; t <= per; t += 1) {
      dep = Math.min(book - salv, (book * factor) / life);
      if (dep < 0) dep = 0;
      book -= dep;
    }
    return String(dep);
  });

  expr = expr.replace(/\bMIRR\s*\(([^()]+)\)/gi, (_m, argsRaw: string) => {
    const p = splitTopLevelArgs(argsRaw);
    if (p.length < 3) return 'NaN';
    const cfs = collectNumericArgs([p[0]]);
    const finRate = resolveNumArg(p[1]);
    const reinvRate = resolveNumArg(p[2]);
    const n = cfs.length;
    if (n < 2) return 'NaN';
    let fvPos = 0;
    let pvNeg = 0;
    cfs.forEach((cf, i) => {
      if (cf >= 0) fvPos += cf * (1 + reinvRate) ** (n - 1 - i);
      else pvNeg += cf / (1 + finRate) ** i;
    });
    if (pvNeg === 0 || fvPos <= 0) return 'NaN';
    return String((-fvPos / pvNeg) ** (1 / (n - 1)) - 1);
  });

  expr = expr.replace(/\b(XNPV|XIRR)\s*\(([^()]+)\)/gi, (_m, fnRaw: string, argsRaw: string) => {
    const fn = fnRaw.toUpperCase();
    const p = splitTopLevelArgs(argsRaw);
    const hasRate = fn === 'XNPV';
    if (p.length < (hasRate ? 3 : 2)) return 'NaN';
    const rateArg = hasRate ? resolveNumArg(p[0]) : 0.1;
    const valArg = p[hasRate ? 1 : 0];
    const dateArg = p[hasRate ? 2 : 1];
    const cfs = collectNumericArgs([valArg]);
    const dateRefs = dateArg.includes(':')
      ? expandRange(dateArg.split(':')[0], dateArg.split(':')[1])
      : [dateArg];
    const dates = dateRefs.map((r) => parseExcelDate(getRawOrEvaluated(r))).filter((d): d is Date => Boolean(d));
    const n = Math.min(cfs.length, dates.length);
    if (n < 2) return 'NaN';
    const t0 = dates[0].getTime();
    const xnpvAt = (r: number) => {
      let sum = 0;
      for (let i = 0; i < n; i += 1) {
        const yrs = (dates[i].getTime() - t0) / (365 * 86400000);
        sum += cfs[i] / (1 + r) ** yrs;
      }
      return sum;
    };
    if (hasRate) return String(xnpvAt(rateArg));
    let r = 0.1;
    for (let iter = 0; iter < 100; iter += 1) {
      let f = 0;
      let df = 0;
      for (let i = 0; i < n; i += 1) {
        const yrs = (dates[i].getTime() - t0) / (365 * 86400000);
        const denom = (1 + r) ** yrs;
        f += cfs[i] / denom;
        df -= (yrs * cfs[i]) / ((1 + r) ** (yrs + 1));
      }
      if (Math.abs(f) < 1e-6) return String(r);
      if (Math.abs(df) < 1e-12) return 'NaN';
      r -= f / df;
      if (!Number.isFinite(r) || r <= -0.999) return 'NaN';
    }
    return String(r);
  });

  expr = expr.replace(/\b(CUMIPMT|CUMPRINC)\s*\(([^()]+)\)/gi, (_m, fnRaw: string, argsRaw: string) => {
    const fn = fnRaw.toUpperCase();
    const p = splitTopLevelArgs(argsRaw);
    if (p.length < 5) return 'NaN';
    const rate = resolveNumArg(p[0]);
    const nper = Math.trunc(resolveNumArg(p[1]));
    const pv = resolveNumArg(p[2]);
    const startP = Math.trunc(resolveNumArg(p[3]));
    const endP = Math.trunc(resolveNumArg(p[4]));
    if (rate <= 0 || nper <= 0 || startP < 1 || endP > nper || startP > endP) return 'NaN';
    const pvif = (1 + rate) ** nper;
    const pmt = (-rate * pv * pvif) / (pvif - 1);
    let total = 0;
    for (let per = startP; per <= endP; per += 1) {
      const balBefore = pv * (1 + rate) ** (per - 1) + pmt * (((1 + rate) ** (per - 1) - 1) / rate);
      const ipmt = -balBefore * rate;
      total += fn === 'CUMIPMT' ? ipmt : pmt - ipmt;
    }
    return String(total);
  });

  expr = expr.replace(/\bFVSCHEDULE\s*\(([^()]+)\)/gi, (_m, argsRaw: string) => {
    const p = splitTopLevelArgs(argsRaw);
    if (p.length < 2) return 'NaN';
    const principal = resolveNumArg(p[0]);
    const rates = collectNumericArgs(p.slice(1));
    return String(rates.reduce((acc, r) => acc * (1 + r), principal));
  });

  expr = expr.replace(/\bPDURATION\s*\(([^()]+)\)/gi, (_m, argsRaw: string) => {
    const p = splitTopLevelArgs(argsRaw);
    if (p.length < 3) return 'NaN';
    const [rate, pv, fv] = p.map(resolveNumArg);
    if (rate <= 0 || pv <= 0 || fv <= 0) return 'NaN';
    return String((Math.log(fv) - Math.log(pv)) / Math.log(1 + rate));
  });

  expr = expr.replace(/\bRRI\s*\(([^()]+)\)/gi, (_m, argsRaw: string) => {
    const p = splitTopLevelArgs(argsRaw);
    if (p.length < 3) return 'NaN';
    const [nper, pv, fv] = p.map(resolveNumArg);
    if (nper <= 0 || pv <= 0 || fv < 0) return 'NaN';
    return String((fv / pv) ** (1 / nper) - 1);
  });

  // === ADVANCED STATISTICS & ENGINEERING NUMERIC FUNCTIONS ===
  expr = expr.replace(/\b(COVAR|RSQ|STEYX|SUMXMY2)\s*\(([^()]+)\)/gi, (_m, fnRaw: string, argsRaw: string) => {
    const fn = fnRaw.toUpperCase();
    const p = splitTopLevelArgs(argsRaw);
    if (p.length < 2) return 'NaN';
    const yArr = collectNumericArgs([p[0]]);
    const xArr = collectNumericArgs([p[1]]);
    const n = Math.min(xArr.length, yArr.length);
    if (n < 2) return 'NaN';
    const xs = xArr.slice(0, n);
    const ys = yArr.slice(0, n);
    if (fn === 'SUMXMY2') {
      let s = 0;
      for (let i = 0; i < n; i += 1) s += (ys[i] - xs[i]) ** 2;
      return String(s);
    }
    const mx = xs.reduce((a, b) => a + b, 0) / n;
    const my = ys.reduce((a, b) => a + b, 0) / n;
    let cov = 0;
    let dx2 = 0;
    let dy2 = 0;
    for (let i = 0; i < n; i += 1) {
      cov += (xs[i] - mx) * (ys[i] - my);
      dx2 += (xs[i] - mx) ** 2;
      dy2 += (ys[i] - my) ** 2;
    }
    if (fn === 'COVAR') return String(cov / n);
    if (fn === 'RSQ') return dx2 === 0 || dy2 === 0 ? 'NaN' : String((cov * cov) / (dx2 * dy2));
    if (n < 3 || dx2 === 0) return 'NaN';
    const sse = Math.max(0, dy2 - (cov * cov) / dx2);
    return String(Math.sqrt(sse / (n - 2)));
  });

  expr = expr.replace(/\b(TRIMMEAN|PERCENTRANK)\s*\(([^()]+)\)/gi, (_m, fnRaw: string, argsRaw: string) => {
    const fn = fnRaw.toUpperCase();
    const p = splitTopLevelArgs(argsRaw);
    if (p.length < 2) return 'NaN';
    const vals = collectNumericArgs([p[0]]).sort((a, b) => a - b);
    const k = resolveNumArg(p[1]);
    if (vals.length === 0 || !Number.isFinite(k)) return 'NaN';
    if (fn === 'TRIMMEAN') {
      if (k < 0 || k >= 1) return 'NaN';
      const cut = Math.floor((vals.length * k) / 2);
      const sliced = vals.slice(cut, vals.length - cut);
      return sliced.length ? String(sliced.reduce((a, b) => a + b, 0) / sliced.length) : 'NaN';
    }
    if (vals.length === 1) return vals[0] === k ? '1' : 'NaN';
    const below = vals.filter((v) => v < k).length;
    return String(below / (vals.length - 1));
  });

  expr = expr.replace(/\b(DEVSQ|SKEW|KURT)\s*\(([^()]+)\)/gi, (_m, fnRaw: string, argsRaw: string) => {
    const fn = fnRaw.toUpperCase();
    const vals = collectNumericArgs(splitTopLevelArgs(argsRaw));
    const n = vals.length;
    if (n === 0) return 'NaN';
    const mean = vals.reduce((a, b) => a + b, 0) / n;
    const d2 = vals.reduce((acc, v) => acc + (v - mean) ** 2, 0);
    if (fn === 'DEVSQ') return String(d2);
    if (n < 3) return 'NaN';
    const sd = Math.sqrt(d2 / (n - 1));
    if (sd === 0) return 'NaN';
    if (fn === 'SKEW') {
      const m3 = vals.reduce((acc, v) => acc + ((v - mean) / sd) ** 3, 0);
      return String((n / ((n - 1) * (n - 2))) * m3);
    }
    if (n < 4) return 'NaN';
    const m4 = vals.reduce((acc, v) => acc + ((v - mean) / sd) ** 4, 0);
    return String(
      ((n * (n + 1)) / ((n - 1) * (n - 2) * (n - 3))) * m4 -
        (3 * (n - 1) ** 2) / ((n - 2) * (n - 3))
    );
  });

  expr = expr.replace(/\bSTANDARDIZE\s*\(([^()]+)\)/gi, (_m, argsRaw: string) => {
    const p = splitTopLevelArgs(argsRaw);
    if (p.length < 3) return 'NaN';
    const [x, mean, sd] = p.map(resolveNumArg);
    return sd <= 0 ? 'NaN' : String((x - mean) / sd);
  });

  expr = expr.replace(/\bCONFIDENCE\s*\(([^()]+)\)/gi, (_m, argsRaw: string) => {
    const p = splitTopLevelArgs(argsRaw);
    if (p.length < 3) return 'NaN';
    const [alpha, sigma, size] = p.map(resolveNumArg);
    if (alpha <= 0 || alpha >= 1 || sigma <= 0 || size < 1) return 'NaN';
    // Rational approximation for z-score at common confidence levels
    const z = alpha <= 0.01 ? 2.575829 : alpha <= 0.05 ? 1.959964 : alpha <= 0.1 ? 1.644854 : 1.959964;
    return String((z * sigma) / Math.sqrt(size));
  });

  expr = expr.replace(/\bNORMDIST\s*\(([^()]+)\)/gi, (_m, argsRaw: string) => {
    const p = splitTopLevelArgs(argsRaw);
    if (p.length < 4) return 'NaN';
    const [x, mean, sd] = [resolveNumArg(p[0]), resolveNumArg(p[1]), resolveNumArg(p[2])];
    const cum = evalBooleanCond(p[3]);
    if (sd <= 0) return 'NaN';
    if (cum) return String(0.5 * (1 + erfApprox((x - mean) / (sd * Math.SQRT2))));
    return String((1 / (sd * Math.sqrt(2 * Math.PI))) * Math.exp(-0.5 * ((x - mean) / sd) ** 2));
  });

  expr = expr.replace(/\bPOISSON\s*\(([^()]+)\)/gi, (_m, argsRaw: string) => {
    const p = splitTopLevelArgs(argsRaw);
    if (p.length < 3) return 'NaN';
    const x = Math.trunc(resolveNumArg(p[0]));
    const mean = resolveNumArg(p[1]);
    const cum = evalBooleanCond(p[2]);
    if (x < 0 || mean < 0) return 'NaN';
    const pmf = (k: number) => (Math.exp(-mean) * mean ** k) / factorial(k);
    if (!cum) return String(pmf(x));
    let sum = 0;
    for (let k = 0; k <= x; k += 1) sum += pmf(k);
    return String(sum);
  });

  expr = expr.replace(/\bBINOMDIST\s*\(([^()]+)\)/gi, (_m, argsRaw: string) => {
    const p = splitTopLevelArgs(argsRaw);
    if (p.length < 4) return 'NaN';
    const s = Math.trunc(resolveNumArg(p[0]));
    const n = Math.trunc(resolveNumArg(p[1]));
    const prob = resolveNumArg(p[2]);
    const cum = evalBooleanCond(p[3]);
    if (s < 0 || s > n || prob < 0 || prob > 1) return 'NaN';
    const pmf = (k: number) => (factorial(n) / (factorial(k) * factorial(n - k))) * prob ** k * (1 - prob) ** (n - k);
    if (!cum) return String(pmf(s));
    let sum = 0;
    for (let k = 0; k <= s; k += 1) sum += pmf(k);
    return String(sum);
  });

  expr = expr.replace(/\bFISHER\s*\(([^()]+)\)/gi, (_m, argsRaw: string) => {
    const r = resolveNumArg(argsRaw);
    return r <= -1 || r >= 1 ? 'NaN' : String(0.5 * Math.log((1 + r) / (1 - r)));
  });

  expr = expr.replace(/\bCONVERT\s*\(([^()]+)\)/gi, (_m, argsRaw: string) => {
    const p = splitTopLevelArgs(argsRaw);
    if (p.length < 3) return 'NaN';
    return String(convertUnits(resolveNumArg(p[0]), resolveStringArg(p[1]), resolveStringArg(p[2])));
  });

  expr = expr.replace(/\b(BIN2DEC|HEX2DEC|OCT2DEC|DECIMAL|ARABIC|UNICODE|NUMBERVALUE)\s*\(([^()]+)\)/gi, (_m, fnRaw: string, argsRaw: string) => {
    const fn = fnRaw.toUpperCase();
    const p = splitTopLevelArgs(argsRaw);
    const s = resolveStringArg(p[0] || '');
    if (fn === 'BIN2DEC') return String(parseInt(s, 2));
    if (fn === 'HEX2DEC') return String(parseInt(s, 16));
    if (fn === 'OCT2DEC') return String(parseInt(s, 8));
    if (fn === 'DECIMAL') return String(parseInt(s, Math.trunc(resolveNumArg(p[1] || '10'))));
    if (fn === 'ARABIC') return String(fromRomanNumeral(s));
    if (fn === 'UNICODE') return s.length > 0 ? String(s.codePointAt(0) ?? NaN) : 'NaN';
    const decSep = p[1] ? resolveStringArg(p[1]) : '.';
    const grpSep = p[2] ? resolveStringArg(p[2]) : ' ';
    const cleaned = s.split(grpSep).join('').replace(decSep, '.');
    return String(Number(cleaned));
  });

  expr = expr.replace(/\b(BITAND|BITOR|BITXOR|BITLSHIFT|BITRSHIFT|DELTA|GESTEP)\s*\(([^()]+)\)/gi, (_m, fnRaw: string, argsRaw: string) => {
    const fn = fnRaw.toUpperCase();
    const p = splitTopLevelArgs(argsRaw);
    const a = resolveNumArg(p[0] || '0');
    const b = p[1] !== undefined ? resolveNumArg(p[1]) : 0;
    if (fn === 'BITAND') return String(Math.trunc(a) & Math.trunc(b));
    if (fn === 'BITOR') return String(Math.trunc(a) | Math.trunc(b));
    if (fn === 'BITXOR') return String(Math.trunc(a) ^ Math.trunc(b));
    if (fn === 'BITLSHIFT') return String(Math.trunc(a) << Math.trunc(b));
    if (fn === 'BITRSHIFT') return String(Math.trunc(a) >> Math.trunc(b));
    if (fn === 'DELTA') return a === b ? '1' : '0';
    return a >= b ? '1' : '0';
  });

  // === ROW, COLUMN, COMPLEX NUMERIC, ERF/ERFC, SERIESSUM, MULTINOMIAL, SUMX2MY2/SUMX2PY2, FINANCE & STATS EXT ===
  expr = expr.replace(/\b(ROW|COLUMN)\s*\(([^()]+)\)/gi, (_m, fnRaw: string, argRaw: string) => {
    const parsed = parseCellRef(argRaw.trim());
    if (!parsed) return 'NaN';
    return fnRaw.toUpperCase() === 'ROW' ? String(parsed.row) : String(parsed.col + 1);
  });

  expr = expr.replace(/\b(IMREAL|IMAGINARY|IMABS|IMARGUMENT)\s*\(([^()]+)\)/gi, (_m, fnRaw: string, argRaw: string) => {
    const z = parseComplexStr(resolveStringArg(argRaw));
    if (!z) return 'NaN';
    const fn = fnRaw.toUpperCase();
    if (fn === 'IMREAL') return String(z.re);
    if (fn === 'IMAGINARY') return String(z.im);
    if (fn === 'IMARGUMENT') return String(Math.atan2(z.im, z.re));
    return String(Math.hypot(z.re, z.im));
  });

  expr = expr.replace(/\b(ERF|ERFC|NORMSINV|NORMSDIST|FISHERINV|GAMMA|GAMMALN)\s*\(([^()]+)\)/gi, (_m, fnRaw: string, argRaw: string) => {
    const x = resolveNumArg(argRaw);
    const fn = fnRaw.toUpperCase();
    if (fn === 'ERF') return String(erfApprox(x));
    if (fn === 'ERFC') return String(1 - erfApprox(x));
    if (fn === 'NORMSINV') return String(normSInvApprox(x));
    if (fn === 'NORMSDIST') return String(0.5 * (1 + erfApprox(x / Math.SQRT2)));
    if (fn === 'FISHERINV') return String(Math.tanh(x));
    if (fn === 'GAMMA') return String(gammaLanczos(x));
    const g = gammaLanczos(x);
    return g > 0 ? String(Math.log(g)) : 'NaN';
  });

  expr = expr.replace(/\bBESSELJ\s*\(([^()]+)\)/gi, (_m, argsRaw: string) => {
    const p = splitTopLevelArgs(argsRaw);
    if (p.length < 2) return 'NaN';
    return String(besselJApprox(resolveNumArg(p[0]), resolveNumArg(p[1])));
  });

  expr = expr.replace(/\bXMATCH\s*\(([^()]+)\)/gi, (_m, argsRaw: string) => {
    const p = splitTopLevelArgs(argsRaw);
    if (p.length < 2 || !p[1].includes(':')) return 'NaN';
    const needle = resolveStringArg(p[0]).trim().toLowerCase();
    const [s, e] = p[1].split(':');
    const refs = expandRange(s, e);
    const searchMode = p[3] ? Math.trunc(resolveNumArg(p[3])) : 1;
    if (searchMode === -1) {
      for (let i = refs.length - 1; i >= 0; i -= 1) {
        if (getRawOrEvaluated(refs[i]).trim().toLowerCase() === needle) return String(i + 1);
      }
      return 'NaN';
    }
    for (let i = 0; i < refs.length; i += 1) {
      if (getRawOrEvaluated(refs[i]).trim().toLowerCase() === needle) return String(i + 1);
    }
    return 'NaN';
  });

  expr = expr.replace(
    /\b(LOGNORM\.DIST|LOGNORM\.INV|NORMINV|CONFIDENCE\.NORM|PERCENTILE\.INC|PERCENTILE\.EXC|QUARTILE\.INC|QUARTILE\.EXC|DURATION|MDURATION|PRICEDISC)\s*\(([^()]+)\)/gi,
    (_m, fnRaw: string, argsRaw: string) => {
      const fn = fnRaw.toUpperCase();
      const p = splitTopLevelArgs(argsRaw);
      if (fn === 'LOGNORM.DIST' && p.length >= 4) {
        const x = resolveNumArg(p[0]);
        const mean = resolveNumArg(p[1]);
        const sd = resolveNumArg(p[2]);
        const cum = /^true|1|истина$/i.test(p[3].trim());
        if (x <= 0 || sd <= 0) return 'NaN';
        if (cum) return String(0.5 * (1 + erfApprox((Math.log(x) - mean) / (sd * Math.SQRT2))));
        return String((1 / (x * sd * Math.sqrt(2 * Math.PI))) * Math.exp(-(((Math.log(x) - mean) ** 2) / (2 * sd * sd))));
      }
      if (fn === 'LOGNORM.INV' && p.length >= 3) {
        const prob = resolveNumArg(p[0]);
        const mean = resolveNumArg(p[1]);
        const sd = resolveNumArg(p[2]);
        if (prob <= 0 || prob >= 1 || sd <= 0) return 'NaN';
        return String(Math.exp(mean + sd * normSInvApprox(prob)));
      }
      if (fn === 'NORMINV' && p.length >= 3) {
        const prob = resolveNumArg(p[0]);
        const mean = resolveNumArg(p[1]);
        const sd = resolveNumArg(p[2]);
        if (prob <= 0 || prob >= 1 || sd <= 0) return 'NaN';
        return String(mean + sd * normSInvApprox(prob));
      }
      if (fn === 'CONFIDENCE.NORM' && p.length >= 3) {
        const alpha = resolveNumArg(p[0]);
        const sd = resolveNumArg(p[1]);
        const size = resolveNumArg(p[2]);
        if (alpha <= 0 || alpha >= 1 || sd <= 0 || size < 1) return 'NaN';
        return String((normSInvApprox(1 - alpha / 2) * sd) / Math.sqrt(size));
      }
      if ((fn === 'PERCENTILE.INC' || fn === 'PERCENTILE.EXC' || fn === 'QUARTILE.INC' || fn === 'QUARTILE.EXC') && p.length >= 2) {
        const vals = collectNumericArgs([p[0]]).sort((a, b) => a - b);
        if (vals.length === 0) return 'NaN';
        const rawK = resolveNumArg(p[1]);
        const k = fn.startsWith('QUARTILE') ? rawK / 4 : rawK;
        if (fn.endsWith('.EXC')) {
          if (k <= 0 || k >= 1) return 'NaN';
          const pos = k * (vals.length + 1) - 1;
          const lo = Math.max(0, Math.min(vals.length - 1, Math.floor(pos)));
          const hi = Math.max(0, Math.min(vals.length - 1, Math.ceil(pos)));
          return String(vals[lo] + (vals[hi] - vals[lo]) * (pos - Math.floor(pos)));
        }
        if (k < 0 || k > 1) return 'NaN';
        const pos = k * (vals.length - 1);
        const lo = Math.floor(pos);
        const hi = Math.ceil(pos);
        return String(vals[lo] + (vals[hi] - vals[lo]) * (pos - lo));
      }
      if ((fn === 'DURATION' || fn === 'MDURATION') && p.length >= 5) {
        const d1 = parseExcelDate(resolveStringArg(p[0]));
        const d2 = parseExcelDate(resolveStringArg(p[1]));
        const coupon = resolveNumArg(p[2]);
        const yld = resolveNumArg(p[3]);
        const freq = Math.trunc(resolveNumArg(p[4]));
        if (!d1 || !d2 || freq <= 0 || d2 <= d1) return 'NaN';
        const years = (d2.getTime() - d1.getTime()) / (365 * 86400000);
        const periods = Math.max(1, Math.round(years * freq));
        const r = yld / freq;
        const c = (coupon * 100) / freq;
        let pvTotal = 0;
        let weightedPv = 0;
        for (let t = 1; t <= periods; t += 1) {
          const cf = t === periods ? c + 100 : c;
          const pv = cf / (1 + r) ** t;
          pvTotal += pv;
          weightedPv += (t / freq) * pv;
        }
        const macDur = pvTotal === 0 ? NaN : weightedPv / pvTotal;
        return String(fn === 'DURATION' ? macDur : macDur / (1 + r));
      }
      if (fn === 'PRICEDISC' && p.length >= 4) {
        const d1 = parseExcelDate(resolveStringArg(p[0]));
        const d2 = parseExcelDate(resolveStringArg(p[1]));
        const disc = resolveNumArg(p[2]);
        const red = resolveNumArg(p[3]);
        if (!d1 || !d2 || d2 <= d1) return 'NaN';
        const dsm = (d2.getTime() - d1.getTime()) / 86400000;
        return String(red - disc * red * (dsm / 360));
      }
      return 'NaN';
    }
  );

  expr = expr.replace(/\b(ISPMT|DOLLARDE|DOLLARFR|DISC|TBILLEQ|TBILLYIELD)\s*\(([^()]+)\)/gi, (_m, fnRaw: string, argsRaw: string) => {
    const fn = fnRaw.toUpperCase();
    const p = splitTopLevelArgs(argsRaw);
    if (fn === 'ISPMT' && p.length >= 4) {
      const rate = resolveNumArg(p[0]);
      const per = resolveNumArg(p[1]);
      const nper = resolveNumArg(p[2]);
      const pv = resolveNumArg(p[3]);
      return nper === 0 ? 'NaN' : String(pv * rate * (per / nper - 1));
    }
    if (fn === 'DOLLARDE' && p.length >= 2) {
      const fracVal = resolveNumArg(p[0]);
      const frac = Math.trunc(resolveNumArg(p[1]));
      if (frac <= 0) return 'NaN';
      const intPart = Math.trunc(fracVal);
      const digits = Math.ceil(Math.log10(frac));
      const rem = (fracVal - intPart) * 10 ** digits;
      return String(intPart + rem / frac);
    }
    if (fn === 'DOLLARFR' && p.length >= 2) {
      const decVal = resolveNumArg(p[0]);
      const frac = Math.trunc(resolveNumArg(p[1]));
      if (frac <= 0) return 'NaN';
      const intPart = Math.trunc(decVal);
      const digits = Math.ceil(Math.log10(frac));
      return String(intPart + ((decVal - intPart) * frac) / 10 ** digits);
    }
    if (p.length >= 3) {
      const d1 = parseExcelDate(resolveStringArg(p[0]));
      const d2 = parseExcelDate(resolveStringArg(p[1]));
      if (!d1 || !d2) return 'NaN';
      const dsm = (d2.getTime() - d1.getTime()) / 86400000;
      if (dsm <= 0) return 'NaN';
      if (fn === 'DISC' && p.length >= 4) {
        const pr = resolveNumArg(p[2]);
        const red = resolveNumArg(p[3]);
        return red === 0 ? 'NaN' : String(((red - pr) / red) * (360 / dsm));
      }
      if (fn === 'TBILLEQ') {
        const disc = resolveNumArg(p[2]);
        return String((365 * disc) / (360 - disc * dsm));
      }
      if (fn === 'TBILLYIELD') {
        const pr = resolveNumArg(p[2]);
        return pr === 0 ? 'NaN' : String(((100 - pr) / pr) * (360 / dsm));
      }
    }
    return 'NaN';
  });

  expr = expr.replace(/\b(EXPONDIST|WEIBULL)\s*\(([^()]+)\)/gi, (_m, fnRaw: string, argsRaw: string) => {
    const fn = fnRaw.toUpperCase();
    const p = splitTopLevelArgs(argsRaw);
    if (fn === 'EXPONDIST' && p.length >= 3) {
      const x = resolveNumArg(p[0]);
      const lam = resolveNumArg(p[1]);
      const cum = /^true|1|истина$/i.test(p[2].trim());
      if (x < 0 || lam <= 0) return 'NaN';
      return String(cum ? 1 - Math.exp(-lam * x) : lam * Math.exp(-lam * x));
    }
    if (fn === 'WEIBULL' && p.length >= 4) {
      const x = resolveNumArg(p[0]);
      const alpha = resolveNumArg(p[1]);
      const beta = resolveNumArg(p[2]);
      const cum = /^true|1|истина$/i.test(p[3].trim());
      if (x < 0 || alpha <= 0 || beta <= 0) return 'NaN';
      return String(
        cum
          ? 1 - Math.exp(-((x / beta) ** alpha))
          : (alpha / beta ** alpha) * x ** (alpha - 1) * Math.exp(-((x / beta) ** alpha))
      );
    }
    return 'NaN';
  });

  expr = expr.replace(/\b(SUMX2MY2|SUMX2PY2)\s*\(([^()]+)\)/gi, (_m, fnRaw: string, argsRaw: string) => {
    const p = splitTopLevelArgs(argsRaw);
    if (p.length < 2) return 'NaN';
    const xs = collectNumericArgs([p[0]]);
    const ys = collectNumericArgs([p[1]]);
    const n = Math.min(xs.length, ys.length);
    if (n === 0) return '0';
    let sum = 0;
    const isPlus = fnRaw.toUpperCase() === 'SUMX2PY2';
    for (let i = 0; i < n; i += 1) {
      sum += isPlus ? xs[i] * xs[i] + ys[i] * ys[i] : xs[i] * xs[i] - ys[i] * ys[i];
    }
    return String(sum);
  });

  expr = expr.replace(/\bSERIESSUM\s*\(([^()]+)\)/gi, (_m, argsRaw: string) => {
    const p = splitTopLevelArgs(argsRaw);
    if (p.length < 4) return 'NaN';
    const x = resolveNumArg(p[0]);
    const n = resolveNumArg(p[1]);
    const m = resolveNumArg(p[2]);
    const coeffs = collectNumericArgs(p.slice(3));
    return String(coeffs.reduce((acc, a, idx) => acc + a * x ** (n + idx * m), 0));
  });

  expr = expr.replace(/\bMULTINOMIAL\s*\(([^()]+)\)/gi, (_m, argsRaw: string) => {
    const vals = collectNumericArgs(splitTopLevelArgs(argsRaw)).map((v) => Math.trunc(v));
    if (vals.length === 0 || vals.some((v) => v < 0)) return 'NaN';
    const sum = vals.reduce((a, b) => a + b, 0);
    const denom = vals.reduce((a, v) => a * factorial(v), 1);
    return String(Math.round(factorial(sum) / denom));
  });

  expr = expr.replace(/\b(ISOWEEKNUM|YEARFRAC|HOUR|MINUTE|SECOND)\s*\(([^()]+)\)/gi, (_m, fnRaw: string, argsRaw: string) => {
    const fn = fnRaw.toUpperCase();
    const p = splitTopLevelArgs(argsRaw);
    if (fn === 'YEARFRAC') {
      if (p.length < 2) return 'NaN';
      const d1 = parseExcelDate(resolveStringArg(p[0]));
      const d2 = parseExcelDate(resolveStringArg(p[1]));
      if (!d1 || !d2) return 'NaN';
      return String(Math.abs(d2.getTime() - d1.getTime()) / (365 * 86400000));
    }
    if (fn === 'ISOWEEKNUM') {
      const d = parseExcelDate(resolveStringArg(p[0] || ''));
      if (!d) return 'NaN';
      const tmp = new Date(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()));
      const dayNum = tmp.getUTCDay() || 7;
      tmp.setUTCDate(tmp.getUTCDate() + 4 - dayNum);
      const yearStart = new Date(Date.UTC(tmp.getUTCFullYear(), 0, 1));
      return String(Math.ceil(((tmp.getTime() - yearStart.getTime()) / 86400000 + 1) / 7));
    }
    const timeStr = resolveStringArg(p[0] || '');
    const m = /(\d{1,2}):(\d{2})(?::(\d{2}))?/.exec(timeStr);
    if (!m) return 'NaN';
    if (fn === 'HOUR') return String(Number(m[1]));
    if (fn === 'MINUTE') return String(Number(m[2]));
    return String(Number(m[3] ?? '0'));
  });

  // === PAIRED STATISTICAL FUNCTIONS (SUMPRODUCT, CORREL, SLOPE, INTERCEPT, FORECAST) ===
  expr = expr.replace(/\bSUMPRODUCT\s*\(([^()]+)\)/gi, (_m, argsRaw: string) => {
    const parts = splitTopLevelArgs(argsRaw);
    const arrays = parts.map((pt) => {
      if (pt.includes(':')) {
        const [s, e] = pt.split(':');
        return expandRange(s, e).map((r) => getNumeric(r));
      }
      return [resolveNumArg(pt)];
    });
    if (arrays.length === 0) return '0';
    const len = Math.min(...arrays.map((a) => a.length));
    let sum = 0;
    for (let i = 0; i < len; i += 1) {
      let prod = 1;
      for (const arr of arrays) prod *= arr[i];
      sum += prod;
    }
    return String(sum);
  });

  expr = expr.replace(/\b(CORREL|SLOPE|INTERCEPT|FORECAST)\s*\(([^()]+)\)/gi, (_m, fnRaw: string, argsRaw: string) => {
    const fn = fnRaw.toUpperCase();
    const p = splitTopLevelArgs(argsRaw);
    const offset = fn === 'FORECAST' ? 1 : 0;
    if (p.length < 2 + offset) return 'NaN';
    const yArr = collectNumericArgs([p[offset]]);
    const xArr = collectNumericArgs([p[offset + 1]]);
    const n = Math.min(xArr.length, yArr.length);
    if (n < 2) return 'NaN';
    const xs = xArr.slice(0, n);
    const ys = yArr.slice(0, n);
    const meanX = xs.reduce((a, b) => a + b, 0) / n;
    const meanY = ys.reduce((a, b) => a + b, 0) / n;
    let num = 0;
    let denX = 0;
    let denY = 0;
    for (let i = 0; i < n; i += 1) {
      const dx = xs[i] - meanX;
      const dy = ys[i] - meanY;
      num += dx * dy;
      denX += dx * dx;
      denY += dy * dy;
    }
    if (fn === 'CORREL') {
      return denX === 0 || denY === 0 ? 'NaN' : String(num / Math.sqrt(denX * denY));
    }
    if (denX === 0) return 'NaN';
    const slope = num / denX;
    const intercept = meanY - slope * meanX;
    if (fn === 'SLOPE') return String(slope);
    if (fn === 'INTERCEPT') return String(intercept);
    const xTarget = resolveNumArg(p[0]);
    return String(intercept + slope * xTarget);
  });

  // === ORDER STATS (LARGE, SMALL, RANK, PERCENTILE, QUARTILE) ===
  expr = expr.replace(/\b(LARGE|SMALL|PERCENTILE|QUARTILE)\s*\(([^()]+)\)/gi, (_m, fnRaw: string, argsRaw: string) => {
    const fn = fnRaw.toUpperCase();
    const parts = splitTopLevelArgs(argsRaw);
    if (parts.length < 2 || !parts[0].includes(':')) return 'NaN';
    const [s, e] = parts[0].split(':');
    const k = resolveNumArg(parts[1]);
    const vals = expandRange(s, e)
      .filter((r) => (grid[r] ?? '').trim() !== '')
      .map((r) => getNumeric(r))
      .filter((n) => Number.isFinite(n));
    if (vals.length === 0) return 'NaN';
    if (fn === 'LARGE' || fn === 'SMALL') {
      vals.sort((a, b) => (fn === 'LARGE' ? b - a : a - b));
      const idx = Math.round(k);
      return idx >= 1 && idx <= vals.length ? String(vals[idx - 1]) : 'NaN';
    }
    vals.sort((a, b) => a - b);
    const pct = fn === 'QUARTILE' ? k / 4 : k;
    if (pct < 0 || pct > 1) return 'NaN';
    const pos = pct * (vals.length - 1);
    const lo = Math.floor(pos);
    const hi = Math.ceil(pos);
    return String(vals[lo] + (vals[hi] - vals[lo]) * (pos - lo));
  });

  expr = expr.replace(/\bRANK\s*\(([^()]+)\)/gi, (_m, argsRaw: string) => {
    const parts = splitTopLevelArgs(argsRaw);
    if (parts.length < 2 || !parts[1].includes(':')) return 'NaN';
    const target = resolveNumArg(parts[0]);
    const [s, e] = parts[1].split(':');
    const asc = parts[2] ? resolveNumArg(parts[2]) !== 0 : false;
    const vals = expandRange(s, e)
      .filter((r) => (grid[r] ?? '').trim() !== '')
      .map((r) => getNumeric(r))
      .filter((n) => Number.isFinite(n));
    vals.sort((a, b) => (asc ? a - b : b - a));
    const idx = vals.findIndex((v) => v === target);
    return idx >= 0 ? String(idx + 1) : 'NaN';
  });

  // === MULTI-CRITERIA IFS (SUMIFS, COUNTIFS, AVERAGEIFS, MAXIFS, MINIFS) ===
  expr = expr.replace(
    /\b(SUMIFS|COUNTIFS|AVERAGEIFS|MAXIFS|MINIFS)\s*\(([^()]+)\)/gi,
    (_m, fnRaw: string, argsRaw: string) => {
      const fn = fnRaw.toUpperCase();
      const parts = splitTopLevelArgs(argsRaw);
      let targetRefs: string[] = [];
      let pairStart = 0;

      if (fn !== 'COUNTIFS') {
        if (parts.length < 3 || !parts[0].includes(':')) return '0';
        const [ss, se] = parts[0].split(':');
        targetRefs = expandRange(ss, se);
        pairStart = 1;
      } else if (parts.length < 2) {
        return '0';
      }

      const pairs: Array<{ refs: string[]; crit: string }> = [];
      for (let i = pairStart; i + 1 < parts.length; i += 2) {
        if (!parts[i].includes(':')) continue;
        const [rs, re] = parts[i].split(':');
        pairs.push({ refs: expandRange(rs, re), crit: parts[i + 1] });
      }
      if (pairs.length === 0) return '0';

      const len = fn === 'COUNTIFS' ? pairs[0].refs.length : targetRefs.length;
      const matchedVals: number[] = [];
      for (let idx = 0; idx < len; idx += 1) {
        const ok = pairs.every((p) => {
          const ref = p.refs[idx];
          if (!ref) return false;
          const val = getRawOrEvaluated(ref);
          return val !== '' && matchesCriterion(val, p.crit);
        });
        if (ok) {
          if (fn === 'COUNTIFS') {
            matchedVals.push(1);
          } else {
            const num = getNumeric(targetRefs[idx]);
            if (Number.isFinite(num)) matchedVals.push(num);
          }
        }
      }
      if (fn === 'COUNTIFS') return String(matchedVals.length);
      if (matchedVals.length === 0) return '0';
      if (fn === 'SUMIFS') return String(matchedVals.reduce((a, b) => a + b, 0));
      if (fn === 'AVERAGEIFS') return String(matchedVals.reduce((a, b) => a + b, 0) / matchedVals.length);
      if (fn === 'MAXIFS') return String(Math.max(...matchedVals));
      return String(Math.min(...matchedVals));
    }
  );

  // === SINGLE-CRITERIA IF (COUNTIF, SUMIF, AVERAGEIF) ===
  expr = expr.replace(
    /\b(COUNTIF|SUMIF|AVERAGEIF)\s*\(([^()]+)\)/gi,
    (_m, fnRaw: string, argsRaw: string) => {
      const fn = fnRaw.toUpperCase();
      const parts = splitTopLevelArgs(argsRaw);
      if (parts.length < 2 || !parts[0].includes(':')) return '0';
      const [s1, e1] = parts[0].split(':');
      const rangeRefs = expandRange(s1, e1);
      const criterion = parts[1];
      const sumRefs =
        parts[2] && parts[2].includes(':')
          ? expandRange(parts[2].split(':')[0], parts[2].split(':')[1])
          : rangeRefs;

      let count = 0;
      let total = 0;
      rangeRefs.forEach((ref, idx) => {
        const val = getRawOrEvaluated(ref);
        if (val !== '' && matchesCriterion(val, criterion)) {
          count += 1;
          const num = getNumeric(sumRefs[idx] || ref);
          if (Number.isFinite(num)) total += num;
        }
      });
      if (fn === 'COUNTIF') return String(count);
      if (fn === 'SUMIF') return String(total);
      return count === 0 ? '0' : String(total / count);
    }
  );

  // === AGGREGATE FUNCTIONS ===
  expr = expr.replace(
    /\b(SUM|SUMSQ|AVERAGE|AVG|MIN|MAX|COUNT|COUNTA|MEDIAN|MODE|PRODUCT|STDEV|STDEVP|VAR|VARP|GEOMEAN|HARMEAN|AVEDEV|GCD|LCM)\s*\(([^()]*)\)/gi,
    (_match, fnNameRaw: string, argsRaw: string) => {
      const fnName = fnNameRaw.toUpperCase();
      const parts = splitTopLevelArgs(argsRaw).filter(Boolean);
      const values: number[] = [];
      let nonEmptyCount = 0;

      for (const part of parts) {
        if (part.includes(':')) {
          const [start, end] = part.split(':');
          for (const ref of expandRange(start, end)) {
            const rawCell = grid[ref];
            if (rawCell !== undefined && rawCell.trim() !== '') {
              nonEmptyCount += 1;
              if (fnName !== 'COUNTA') values.push(getNumeric(ref));
            }
          }
        } else if (/^\$?[A-Z]+\$?\d+$/i.test(part)) {
          const evaluated = getRawOrEvaluated(part);
          if (evaluated.trim() !== '') nonEmptyCount += 1;
          if (fnName !== 'COUNTA') values.push(getNumeric(part));
        } else {
          const literal = resolveNumArg(part);
          if (part.trim() !== '') nonEmptyCount += 1;
          if (Number.isFinite(literal)) values.push(literal);
        }
      }

      if (fnName === 'COUNTA') return String(nonEmptyCount);
      if (values.some((v) => Number.isNaN(v))) return 'NaN';
      if (fnName === 'COUNT') return String(values.length);
      if (values.length === 0) return '0';
      if (fnName === 'SUM') return String(values.reduce((a, b) => a + b, 0));
      if (fnName === 'SUMSQ') return String(values.reduce((a, b) => a + b * b, 0));
      if (fnName === 'AVERAGE' || fnName === 'AVG') {
        return String(values.reduce((a, b) => a + b, 0) / values.length);
      }
      if (fnName === 'MIN') return String(Math.min(...values));
      if (fnName === 'MAX') return String(Math.max(...values));
      if (fnName === 'PRODUCT') return String(values.reduce((a, b) => a * b, 1));
      if (fnName === 'MEDIAN') {
        const sorted = [...values].sort((a, b) => a - b);
        const mid = Math.floor(sorted.length / 2);
        return String(sorted.length % 2 === 0 ? (sorted[mid - 1] + sorted[mid]) / 2 : sorted[mid]);
      }
      if (fnName === 'MODE') {
        const freq = new Map<number, number>();
        let bestVal = values[0];
        let bestCount = 0;
        for (const v of values) {
          const c = (freq.get(v) || 0) + 1;
          freq.set(v, c);
          if (c > bestCount) {
            bestCount = c;
            bestVal = v;
          }
        }
        return String(bestVal);
      }
      if (fnName === 'GEOMEAN') {
        if (values.some((v) => v <= 0)) return 'NaN';
        return String(Math.exp(values.reduce((a, v) => a + Math.log(v), 0) / values.length));
      }
      if (fnName === 'HARMEAN') {
        if (values.some((v) => v <= 0)) return 'NaN';
        return String(values.length / values.reduce((a, v) => a + 1 / v, 0));
      }
      if (fnName === 'AVEDEV') {
        const mean = values.reduce((a, b) => a + b, 0) / values.length;
        return String(values.reduce((a, v) => a + Math.abs(v - mean), 0) / values.length);
      }
      if (fnName === 'GCD') {
        return String(values.reduce((a, b) => gcdTwo(a, b)));
      }
      if (fnName === 'LCM') {
        return String(
          values.reduce((a, b) => {
            const g = gcdTwo(a, b);
            return g === 0 ? 0 : Math.abs(Math.trunc(a) * Math.trunc(b)) / g;
          })
        );
      }
      if (fnName === 'VAR' || fnName === 'STDEV' || fnName === 'VARP' || fnName === 'STDEVP') {
        const denom = fnName === 'VARP' || fnName === 'STDEVP' ? values.length : values.length - 1;
        if (denom <= 0) return '0';
        const mean = values.reduce((a, b) => a + b, 0) / values.length;
        const variance = values.reduce((acc, v) => acc + (v - mean) ** 2, 0) / denom;
        return String(fnName === 'VAR' || fnName === 'VARP' ? variance : Math.sqrt(variance));
      }
      return '0';
    }
  );

  // === MATH & TRIG FUNCTIONS (3 passes so nested expressions like ROUND(DEGREES(ASIN(0.5)), 1) resolve cleanly) ===
  for (let pass = 0; pass < 3; pass += 1) {
    expr = expr.replace(
      /\b(ISO\.CEILING|FLOOR\.MATH|CEILING\.MATH|PERMUTATIONA|ABS|SIGN|SQRT|SQRTPI|ROUND|ROUNDUP|ROUNDDOWN|MROUND|TRUNC|EVEN|ODD|POWER|EXP|LN|LOG|LOG10|MOD|QUOTIENT|INT|FLOOR|CEILING|FACTDOUBLE|FACT|COMBINA|COMBIN|PERMUT|CSCH|SECH|COTH|ACOTH|SINH|COSH|TANH|ASINH|ACOSH|ATANH|ASIN|ACOS|ATAN2|ATAN|ACOT|SIN|COS|TAN|COT|CSC|SEC|RADIANS|DEGREES)\s*\(([^()]+)\)/gi,
      (_m, fnRaw: string, argsRaw: string) => {
        const fn = fnRaw.toUpperCase();
        const parts = splitTopLevelArgs(argsRaw);
        const val = resolveNumArg(parts[0] || '');
        if (!Number.isFinite(val)) return 'NaN';
        if (fn === 'ABS') return String(Math.abs(val));
        if (fn === 'SIGN') return String(Math.sign(val));
        if (fn === 'SQRT') return val < 0 ? 'NaN' : String(Math.sqrt(val));
        if (fn === 'SQRTPI') return val < 0 ? 'NaN' : String(Math.sqrt(val * Math.PI));
        if (fn === 'INT') return String(Math.floor(val));
        if (fn === 'EXP') return String(Math.exp(val));
        if (fn === 'LN') return val <= 0 ? 'NaN' : String(Math.log(val));
        if (fn === 'LOG10') return val <= 0 ? 'NaN' : String(Math.log10(val));
        if (fn === 'LOG') {
          const base = parts[1] ? resolveNumArg(parts[1]) : 10;
          return val <= 0 || base <= 0 || base === 1 ? 'NaN' : String(Math.log(val) / Math.log(base));
        }
        if (fn === 'SIN') return String(Math.sin(val));
        if (fn === 'COS') return String(Math.cos(val));
        if (fn === 'TAN') return String(Math.tan(val));
        if (fn === 'COT') {
          const t = Math.tan(val);
          return Math.abs(t) < 1e-12 ? 'NaN' : String(1 / t);
        }
        if (fn === 'CSC') {
          const s = Math.sin(val);
          return Math.abs(s) < 1e-12 ? 'NaN' : String(1 / s);
        }
        if (fn === 'SEC') {
          const c = Math.cos(val);
          return Math.abs(c) < 1e-12 ? 'NaN' : String(1 / c);
        }
        if (fn === 'ACOT') return String(Math.PI / 2 - Math.atan(val));
        if (fn === 'ASIN') return val < -1 || val > 1 ? 'NaN' : String(Math.asin(val));
        if (fn === 'ACOS') return val < -1 || val > 1 ? 'NaN' : String(Math.acos(val));
        if (fn === 'ATAN') return String(Math.atan(val));
        if (fn === 'ATAN2') {
          const y = resolveNumArg(parts[1] || '0');
          return String(Math.atan2(y, val));
        }
        if (fn === 'SINH') return String(Math.sinh(val));
        if (fn === 'COSH') return String(Math.cosh(val));
        if (fn === 'TANH') return String(Math.tanh(val));
        if (fn === 'CSCH') return val === 0 ? 'NaN' : String(1 / Math.sinh(val));
        if (fn === 'SECH') return String(1 / Math.cosh(val));
        if (fn === 'COTH') return val === 0 ? 'NaN' : String(1 / Math.tanh(val));
        if (fn === 'ACOTH') return Math.abs(val) <= 1 ? 'NaN' : String(0.5 * Math.log((val + 1) / (val - 1)));
        if (fn === 'ASINH') return String(Math.asinh(val));
        if (fn === 'ACOSH') return val < 1 ? 'NaN' : String(Math.acosh(val));
        if (fn === 'ATANH') return Math.abs(val) >= 1 ? 'NaN' : String(Math.atanh(val));
        if (fn === 'RADIANS') return String((val * Math.PI) / 180);
        if (fn === 'DEGREES') return String((val * 180) / Math.PI);
        if (fn === 'FACT') return String(factorial(val));
        if (fn === 'FACTDOUBLE') {
          const n = Math.trunc(val);
          if (n < 0 || n > 30) return 'NaN';
          let res = 1;
          for (let k = n; k > 1; k -= 2) res *= k;
          return String(res);
        }
        if (fn === 'EVEN') {
          const ceil = Math.ceil(Math.abs(val));
          const ev = ceil % 2 === 0 ? ceil : ceil + 1;
          return String(val < 0 ? -ev : ev);
        }
        if (fn === 'ODD') {
          const ceil = Math.ceil(Math.abs(val));
          const od = ceil % 2 === 1 ? ceil : ceil + 1;
          return String(val < 0 ? -od : od);
        }
        if (fn === 'ROUND' || fn === 'ROUNDUP' || fn === 'ROUNDDOWN' || fn === 'TRUNC') {
          const digits = parts[1] ? Math.max(-6, Math.min(8, Math.trunc(resolveNumArg(parts[1])))) : 0;
          const factor = 10 ** digits;
          if (fn === 'ROUND') return String(Math.round(val * factor) / factor);
          if (fn === 'ROUNDUP') return String((val >= 0 ? Math.ceil(val * factor) : Math.floor(val * factor)) / factor);
          return String(Math.trunc(val * factor) / factor);
        }
        if (fn === 'MROUND') {
          const mult = resolveNumArg(parts[1] || '1');
          return mult === 0 ? '0' : String(Math.round(val / mult) * mult);
        }
        if (fn === 'POWER' || fn === 'PERMUTATIONA') {
          const exp = resolveNumArg(parts[1] || '1');
          return Number.isFinite(exp) ? String(val ** exp) : 'NaN';
        }
        if (fn === 'MOD') {
          const div = resolveNumArg(parts[1] || '1');
          return Number.isFinite(div) && div !== 0 ? String(val % div) : 'NaN';
        }
        if (fn === 'QUOTIENT') {
          const div = resolveNumArg(parts[1] || '1');
          return Number.isFinite(div) && div !== 0 ? String(Math.trunc(val / div)) : 'NaN';
        }
        if (fn === 'FLOOR' || fn === 'FLOOR.MATH') {
          const step = resolveNumArg(parts[1] || '1');
          return Number.isFinite(step) && step !== 0 ? String(Math.floor(val / step) * step) : 'NaN';
        }
        if (fn === 'CEILING' || fn === 'CEILING.MATH' || fn === 'ISO.CEILING') {
          const step = Math.abs(resolveNumArg(parts[1] || '1'));
          return Number.isFinite(step) && step !== 0 ? String(Math.ceil(val / step) * step) : 'NaN';
        }
        if (fn === 'COMBIN' || fn === 'COMBINA' || fn === 'PERMUT') {
          const n = Math.trunc(val);
          const k = Math.trunc(resolveNumArg(parts[1] || '0'));
          if (fn === 'COMBINA') {
            if (n < 0 || k < 0) return 'NaN';
            if (k === 0) return '1';
            const top = n + k - 1;
            return String(Math.round(factorial(top) / (factorial(k) * factorial(top - k))));
          }
          if (n < 0 || k < 0 || k > n) return 'NaN';
          const perm = factorial(n) / factorial(n - k);
          return String(fn === 'PERMUT' ? perm : Math.round(perm / factorial(k)));
        }
        return String(val);
      }
    );
  }

  // Evaluate IF(cond, trueVal, falseVal)
  const ifMatch = /^IF\s*\((.+)\)$/i.exec(expr);
  if (ifMatch) {
    const parts = splitTopLevelArgs(ifMatch[1]);
    if (parts.length >= 3) {
      const passed = evalBooleanCond(parts[0]);
      return passed ? resolveStringArg(parts[1]) : resolveStringArg(parts[2]);
    }
  }

  // Replace remaining cell references (including $A$1 absolute syntax)
  let hadCycle = false;
  const withRefs = expr.replace(/(?<![A-Z0-9_])\$?([A-Z]+)\$?(\d+)\b/gi, (_m, col: string, row: string) => {
    const val = evaluateCellValue(`${col.toUpperCase()}${row}`, grid, nextVisited, namedRanges, memo);
    if (val === '#CYCLE!') {
      hadCycle = true;
      return '0';
    }
    const num = Number(val.replace(',', '.'));
    return Number.isFinite(num) ? String(num) : '0';
  });

  if (hadCycle) return '#CYCLE!';
  if (withRefs.includes('NaN')) {
    const hfFallback = evaluateCellWithHyperFormula(cellId, grid, RU_EXCEL_FUNCTION_ALIASES, namedRanges);
    if (hfFallback !== null) return hfFallback;
    return '#ERR!';
  }

  const computed = safeEvalArithmetic(withRefs);
  if (!Number.isFinite(computed)) {
    const hfFallback = evaluateCellWithHyperFormula(cellId, grid, RU_EXCEL_FUNCTION_ALIASES, namedRanges);
    if (hfFallback !== null) return hfFallback;
    return '#ERR!';
  }
  return Number.isInteger(computed) ? String(computed) : String(Number(computed.toFixed(4)));
}

export const MERGED_EXCEL_FUNCTION_CATALOG: ExcelFunctionDoc[] = buildMergedExcelFunctionCatalog(
  EXCEL_FUNCTION_CATALOG,
  RU_EXCEL_FUNCTION_ALIASES
);

export const TOTAL_EXCEL_FORMULAS_COUNT = MERGED_EXCEL_FUNCTION_CATALOG.length;

export function gridToCsv(grid: CellGrid, rows: number, cols: number, namedRanges?: NamedRangesMap): string {
  const lines: string[] = [];
  const memo = new Map<string, string>();
  for (let r = 1; r <= rows; r += 1) {
    const rowVals: string[] = [];
    for (let c = 0; c < cols; c += 1) {
      const ref = `${colIndexToLetter(c)}${r}`;
      const val = evaluateCellValue(ref, grid, new Set(), namedRanges, memo);
      const escaped = /[",\n]/.test(val) ? `"${val.replace(/"/g, '""')}"` : val;
      rowVals.push(escaped);
    }
    if (rowVals.some((v) => v !== '')) {
      lines.push(rowVals.join(','));
    }
  }
  return lines.join('\n');
}
