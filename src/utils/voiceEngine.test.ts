import test from 'node:test';
import assert from 'node:assert/strict';
import {
  VOICE_FEATURES,
  formatDictatedPunctuation,
  dictatedTextToHtml,
  parseExcelCellReference,
  buildExcelFormulaFromVoice,
  parseVoiceCommand,
} from './voiceEngine';

test('VOICE_FEATURES contains exactly 20 well-defined features with unique IDs', () => {
  assert.equal(VOICE_FEATURES.length, 20);
  const ids = new Set(VOICE_FEATURES.map((f) => f.id));
  assert.equal(ids.size, 20);

  // Check 1..20 continuous numbering
  for (let i = 1; i <= 20; i++) {
    const feature = VOICE_FEATURES.find((f) => f.num === i);
    assert.ok(feature, `Feature #${i} exists`);
    assert.ok(feature.title.length > 0);
    assert.ok(feature.commandPattern.length > 0);
    assert.ok(feature.demoPhrase.length > 0);
    assert.ok(feature.description.length > 0);
  }
});

test('formatDictatedPunctuation converts spoken tokens and capitalizes sentences', () => {
  const raw = 'привет запятая это тестовый отчет точка новый абзац повестка дня утверждена восклицательный знак';
  const formatted = formatDictatedPunctuation(raw);
  assert.equal(
    formatted,
    'Привет, это тестовый отчет.\n\nПовестка дня утверждена!'
  );

  const rawParentheses = 'открыть скобку важное примечание закрыть скобку точка';
  const formattedParentheses = formatDictatedPunctuation(rawParentheses);
  assert.equal(formattedParentheses, '(Важное примечание).');
});

test('dictatedTextToHtml creates safe sanitized HTML paragraphs', () => {
  const text = 'Первый абзац документа.\n\nВторой абзац с <script>alert(1)</script> тегами.';
  const html = dictatedTextToHtml(text);
  assert.ok(html.includes('<p>Первый абзац документа.</p>'));
  assert.ok(html.includes('&lt;script&gt;alert(1)&lt;/script&gt;'));
  assert.ok(!html.includes('<script>'));
});

test('parseExcelCellReference recognizes Latin, Cyrillic, and spoken numbers', () => {
  assert.equal(parseExcelCellReference('ячейка B4'), 'B4');
  assert.equal(parseExcelCellReference('Б 4'), 'B4');
  assert.equal(parseExcelCellReference('ячейка А 1'), 'A1');
  assert.equal(parseExcelCellReference('перейди в ячейку с10'), 'C10');
  assert.equal(parseExcelCellReference('ячейка B один'), 'B1');
  assert.equal(parseExcelCellReference('ячейка C пять'), 'C5');
});

test('buildExcelFormulaFromVoice generates valid Excel formulas', () => {
  const f1 = buildExcelFormulaFromVoice('посчитай сумму диапазона B1:B10');
  assert.ok(f1);
  assert.equal(f1.formula, '=SUM(B1:B10)');

  const f2 = buildExcelFormulaFromVoice('сумма столбца B');
  assert.ok(f2);
  assert.equal(f2.formula, '=SUM(B1:B20)');

  const f3 = buildExcelFormulaFromVoice('среднее диапазона C1:C5');
  assert.ok(f3);
  assert.equal(f3.formula, '=AVERAGE(C1:C5)');

  const f4 = buildExcelFormulaFromVoice('посчитай сумму', 'D15');
  assert.ok(f4);
  assert.equal(f4.formula, '=SUM(D5:D14)');
});

test('Voice Features 1-4: Suite Navigation, Themes, Fullscreen, and Panels', () => {
  // v1: Switch module
  const rWord = parseVoiceCommand('переключи на ворд');
  assert.equal(rWord.featureId, 'v1');
  assert.equal(rWord.action.type, 'switch_module');
  if (rWord.action.type === 'switch_module') assert.equal(rWord.action.module, 'word');

  const rExcel = parseVoiceCommand('открой эксель');
  assert.equal(rExcel.featureId, 'v1');
  assert.equal(rExcel.action.type, 'switch_module');
  if (rExcel.action.type === 'switch_module') assert.equal(rExcel.action.module, 'excel');

  const rSlides = parseVoiceCommand('переключи на слайды');
  assert.equal(rSlides.featureId, 'v1');
  assert.equal(rSlides.action.type, 'switch_module');
  if (rSlides.action.type === 'switch_module') assert.equal(rSlides.action.module, 'powerpoint');

  // v2: Themes
  const rDark = parseVoiceCommand('включи тёмную тему');
  assert.equal(rDark.featureId, 'v2');
  assert.equal(rDark.action.type, 'switch_theme');
  if (rDark.action.type === 'switch_theme') assert.equal(rDark.action.theme, 'dark');

  const rLight = parseVoiceCommand('светлая тема');
  assert.equal(rLight.featureId, 'v2');
  if (rLight.action.type === 'switch_theme') assert.equal(rLight.action.theme, 'light');

  // v3: Fullscreen & Slideshow
  const rShow = parseVoiceCommand('показ слайдов');
  assert.equal(rShow.featureId, 'v3');
  assert.equal(rShow.action.type, 'toggle_fullscreen');

  // v4: Panels & Modals
  const rPro = parseVoiceCommand('открой про инструменты');
  assert.equal(rPro.featureId, 'v4');
  assert.equal(rPro.action.type, 'open_modal');
  if (rPro.action.type === 'open_modal') assert.equal(rPro.action.modal, 'pro');

  const rPalette = parseVoiceCommand('открой палитру');
  assert.equal(rPalette.featureId, 'v4');
  if (rPalette.action.type === 'open_modal') assert.equal(rPalette.action.modal, 'palette');
});

test('Voice Features 5-10: Word Dictation, TTS, Formatting, Templates, and Clipboard', () => {
  // v5: Dictation
  const rDict = parseVoiceCommand('диктуй: Привет запятая мир точка');
  assert.equal(rDict.featureId, 'v5');
  assert.equal(rDict.action.type, 'word_dictate');
  if (rDict.action.type === 'word_dictate') {
    assert.equal(rDict.action.text, 'Привет, мир.');
    assert.equal(rDict.action.formattedHtml, '<p>Привет, мир.</p>');
  }

  // v6: TTS Read aloud
  const rTts = parseVoiceCommand('прочитай документ вслух', {
    activeModule: 'word',
    isDarkMode: false,
    wordText: 'Текст договора поставки',
  });
  assert.equal(rTts.featureId, 'v6');
  assert.equal(rTts.action.type, 'speak_text');
  if (rTts.action.type === 'speak_text') {
    assert.equal(rTts.action.source, 'word');
    assert.equal(rTts.action.text, 'Текст договора поставки');
  }

  const rStop = parseVoiceCommand('стоп чтение');
  assert.equal(rStop.featureId, 'v6');
  assert.equal(rStop.action.type, 'stop_speaking');

  // v7: Formatting
  const rBold = parseVoiceCommand('сделай жирным');
  assert.equal(rBold.featureId, 'v7');
  if (rBold.action.type === 'word_format') assert.equal(rBold.action.format, 'bold');

  const rH1 = parseVoiceCommand('заголовок 1');
  assert.equal(rH1.featureId, 'v7');
  if (rH1.action.type === 'word_format') assert.equal(rH1.action.format, 'h1');

  // v8: Table
  const rTable = parseVoiceCommand('вставь таблицу 4 на 3');
  assert.equal(rTable.featureId, 'v8');
  if (rTable.action.type === 'word_insert_table') {
    assert.equal(rTable.action.rows, 4);
    assert.equal(rTable.action.cols, 3);
  }

  // v9: Invoice & Watermark
  const rInvoice = parseVoiceCommand('вставь счёт на оплату');
  assert.equal(rInvoice.featureId, 'v9');
  if (rInvoice.action.type === 'word_insert_template') assert.equal(rInvoice.action.template, 'invoice');

  const rWatermark = parseVoiceCommand('добавь водяной знак СЕКРЕТНО');
  assert.equal(rWatermark.featureId, 'v9');
  if (rWatermark.action.type === 'word_insert_template') {
    assert.equal(rWatermark.action.template, 'watermark');
    assert.equal(rWatermark.action.arg, 'СЕКРЕТНО');
  }

  // v10: Select & Clear
  const rSelect = parseVoiceCommand('выдели всё');
  assert.equal(rSelect.featureId, 'v10');
  if (rSelect.action.type === 'word_command') assert.equal(rSelect.action.action, 'select_all');

  const rClear = parseVoiceCommand('очисти документ');
  assert.equal(rClear.featureId, 'v10');
  if (rClear.action.type === 'word_command') assert.equal(rClear.action.action, 'clear');
});

test('Voice Features 11-16: Excel Navigation, Values, Formulas, Sheets, Charts, and Cell TTS', () => {
  // v11: Navigate cell
  const rCell = parseVoiceCommand('перейди в ячейку B4');
  assert.equal(rCell.featureId, 'v11');
  if (rCell.action.type === 'excel_select_cell') assert.equal(rCell.action.cell, 'B4');

  // v12: Set value
  const rVal = parseVoiceCommand('запиши 15000 в ячейку');
  assert.equal(rVal.featureId, 'v12');
  if (rVal.action.type === 'excel_set_cell_value') assert.equal(rVal.action.value, '15000');

  // v13: Insert formula
  const rForm = parseVoiceCommand('посчитай сумму диапазона B1:B10');
  assert.equal(rForm.featureId, 'v13');
  if (rForm.action.type === 'excel_insert_formula') assert.equal(rForm.action.formula, '=SUM(B1:B10)');

  // v14: Manage sheets
  const rSheet = parseVoiceCommand('создай лист Продажи_2026');
  assert.equal(rSheet.featureId, 'v14');
  if (rSheet.action.type === 'excel_sheet_action') {
    assert.equal(rSheet.action.action, 'create');
    assert.equal(rSheet.action.sheetName, 'Продажи_2026');
  }

  // v15: Chart
  const rChart = parseVoiceCommand('построй столбчатую диаграмму');
  assert.equal(rChart.featureId, 'v15');
  if (rChart.action.type === 'excel_show_chart') assert.equal(rChart.action.chartType, 'bar');

  // v16: Read cell
  const rReadCell = parseVoiceCommand('озвучь значение ячейки', {
    activeModule: 'excel',
    isDarkMode: false,
    excelActiveCell: 'B4',
    excelActiveCellValue: '15000',
  });
  assert.equal(rReadCell.featureId, 'v16');
  assert.equal(rReadCell.action.type, 'speak_text');
  if (rReadCell.action.type === 'speak_text') {
    assert.equal(rReadCell.action.source, 'excel_cell');
    assert.ok(rReadCell.action.text.includes('15000'));
  }
});

test('Voice Features 17-20: Slides Navigation, Add Layout, Themes, and Speaker Notes TTS', () => {
  // v17: Slides navigation
  const rNext = parseVoiceCommand('следующий слайд');
  assert.equal(rNext.featureId, 'v17');
  if (rNext.action.type === 'slides_navigate') assert.equal(rNext.action.direction, 'next');

  const rPrev = parseVoiceCommand('предыдущий слайд');
  assert.equal(rPrev.featureId, 'v17');
  if (rPrev.action.type === 'slides_navigate') assert.equal(rPrev.action.direction, 'prev');

  const rJump = parseVoiceCommand('перейди на слайд 3');
  assert.equal(rJump.featureId, 'v17');
  if (rJump.action.type === 'slides_navigate') {
    assert.equal(rJump.action.direction, 'jump');
    assert.equal(rJump.action.slideIndex, 3);
  }

  // v18: Add layout
  const rSlide2Col = parseVoiceCommand('добавь слайд 2 колонки');
  assert.equal(rSlide2Col.featureId, 'v18');
  if (rSlide2Col.action.type === 'slides_add') assert.equal(rSlide2Col.action.layout, 'two-column');

  const rSlideKpi = parseVoiceCommand('добавь слайд KPI');
  assert.equal(rSlideKpi.featureId, 'v18');
  if (rSlideKpi.action.type === 'slides_add') assert.equal(rSlideKpi.action.layout, 'kpi');

  // v19: Change theme
  const rTheme = parseVoiceCommand('смени тему на изумруд');
  assert.equal(rTheme.featureId, 'v19');
  if (rTheme.action.type === 'slides_theme') assert.equal(rTheme.action.themeId, 'emerald');

  // v20: Speaker notes
  const rNotes = parseVoiceCommand('прочитай заметки докладчика', {
    activeModule: 'powerpoint',
    isDarkMode: false,
    activeSlideNotes: 'Обратить внимание на рост выручки во 2 квартале.',
  });
  assert.equal(rNotes.featureId, 'v20');
  assert.equal(rNotes.action.type, 'speak_text');
  if (rNotes.action.type === 'speak_text') {
    assert.equal(rNotes.action.source, 'slides_notes');
    assert.equal(rNotes.action.text, 'Обратить внимание на рост выручки во 2 квартале.');
  }
});

test('Bonus: AI natural-language prompt routing with prefix', () => {
  const rAi = parseVoiceCommand('ИИ: переведи весь документ на английский и добавь резюме');
  assert.equal(rAi.action.type, 'ai_prompt');
  if (rAi.action.type === 'ai_prompt') {
    assert.equal(rAi.action.prompt, 'переведи весь документ на английский и добавь резюме');
  }
});

test('Extended Voice Commands: lists, quotes, Excel directions, target cell, sheet delete, focus & modals', () => {
  const rList = parseVoiceCommand('вставь маркированный список');
  assert.equal(rList.action.type, 'word_format');
  if (rList.action.type === 'word_format') assert.equal(rList.action.format, 'bulletList');

  const rQuote = parseVoiceCommand('вставь цитату');
  assert.equal(rQuote.action.type, 'word_format');
  if (rQuote.action.type === 'word_format') assert.equal(rQuote.action.format, 'blockquote');

  const rLeft = parseVoiceCommand('шаг влево');
  assert.equal(rLeft.action.type, 'excel_select_cell');
  if (rLeft.action.type === 'excel_select_cell') assert.equal(rLeft.action.cell, 'LEFT');

  const rRight = parseVoiceCommand('шаг вправо');
  assert.equal(rRight.action.type, 'excel_select_cell');
  if (rRight.action.type === 'excel_select_cell') assert.equal(rRight.action.cell, 'RIGHT');

  const rTargetCell = parseVoiceCommand('запиши 25000 в C4');
  assert.equal(rTargetCell.action.type, 'excel_set_cell_value');
  if (rTargetCell.action.type === 'excel_set_cell_value') {
    assert.equal(rTargetCell.action.value, '25000');
    assert.equal(rTargetCell.action.cell, 'C4');
  }

  const rDelSheet = parseVoiceCommand('удали лист Черновик');
  assert.equal(rDelSheet.action.type, 'excel_sheet_action');
  if (rDelSheet.action.type === 'excel_sheet_action') {
    assert.equal(rDelSheet.action.action, 'delete');
    assert.equal(rDelSheet.action.sheetName, 'Черновик');
  }

  const rFocus = parseVoiceCommand('режим фокуса');
  assert.equal(rFocus.action.type, 'toggle_focus');

  const rLib = parseVoiceCommand('открой мои документы');
  assert.equal(rLib.action.type, 'open_modal');
  if (rLib.action.type === 'open_modal') assert.equal(rLib.action.modal, 'library');

  const rAudit = parseVoiceCommand('проверка пакета');
  assert.equal(rAudit.action.type, 'open_modal');
  if (rAudit.action.type === 'open_modal') assert.equal(rAudit.action.modal, 'audit');
});

