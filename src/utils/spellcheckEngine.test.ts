import test from 'node:test';
import assert from 'node:assert/strict';
import {
  auditTextSpelling,
  checkWordSpelling,
  suggestSpellingCorrections,
  replaceMisspelledWordInHtml,
  addWordToCustomDictionary,
} from './spellcheckEngine';
import { resampleTo16kHz, mergePcmChunks } from './offlineWhisperStt';

test('spellcheckEngine: detects Russian & English typos via nspell and suggests fixes', () => {
  assert.equal(checkWordSpelling('документ'), true);
  assert.equal(checkWordSpelling('документа'), true);
  assert.equal(checkWordSpelling('document'), true);
  assert.equal(checkWordSpelling('documents'), true);

  assert.equal(checkWordSpelling('докумнет'), false);
  const ruSuggestions = suggestSpellingCorrections('докумнет');
  assert.ok(ruSuggestions.includes('документ'), `Expected документ in ${ruSuggestions.join(', ')}`);

  assert.equal(checkWordSpelling('documnt'), false);
  const enSuggestions = suggestSpellingCorrections('documnt');
  assert.ok(enSuggestions.includes('document'), `Expected document in ${enSuggestions.join(', ')}`);
});

test('spellcheckEngine: auditTextSpelling ignores URLs, emails, variables and reports real typos', () => {
  const sample =
    'Наш проэкт OmniOffice готовит докумнет для {{Клиент}} (support@example.com, https://github.com/thodstein/OmniOffice). Проверить documnt и призентация.';
  const res = auditTextSpelling(sample);
  const flagged = res.issues.map((i) => i.normalized);
  assert.ok(flagged.includes('проэкт'));
  assert.ok(flagged.includes('докумнет'));
  assert.ok(flagged.includes('documnt'));
  assert.ok(flagged.includes('призентация'));
  assert.ok(!flagged.includes('omnioffice'));
  assert.ok(!flagged.includes('клиент'));
});

test('spellcheckEngine: replaceMisspelledWordInHtml preserves tags and capitalization', () => {
  const html = '<h1 class="documnt-title">Докумнет</h1><p>Этот докумнет готов.</p>';
  const out = replaceMisspelledWordInHtml(html, 'докумнет', 'документ');
  assert.equal(out.replacements, 2);
  assert.equal(out.html, '<h1 class="documnt-title">Документ</h1><p>Этот документ готов.</p>');
});

test('spellcheckEngine: addWordToCustomDictionary whitelists new word immediately', () => {
  assert.equal(checkWordSpelling('Омникортест'), false);
  addWordToCustomDictionary('Омникортест');
  assert.equal(checkWordSpelling('Омникортест'), true);
});

test('offlineWhisperStt: resampleTo16kHz and mergePcmChunks transform 48kHz audio accurately', () => {
  const c1 = new Float32Array(2400).fill(0.5);
  const c2 = new Float32Array(2400).fill(-0.25);
  const merged = mergePcmChunks([c1, c2]);
  assert.equal(merged.length, 4800);

  const pcm16k = resampleTo16kHz(merged, 48000);
  assert.equal(pcm16k.length, 1600);
  assert.ok(Math.abs(pcm16k[10] - 0.5) < 0.01);
  assert.ok(Math.abs(pcm16k[1500] - -0.25) < 0.01);
});
