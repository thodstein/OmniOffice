import test from 'node:test';
import assert from 'node:assert/strict';
import {
  createLibraryEntry,
  upsertLibraryEntry,
  togglePinEntry,
  renameLibraryEntry,
  duplicateLibraryEntry,
  deleteLibraryEntry,
  filterLibraryEntries,
  formatRelativeTimeRu,
} from './documentLibrary';

test('documentLibrary: create, upsert deduplicates by module+title, preserves pin', () => {
  const first = createLibraryEntry({
    id: 'doc-1',
    module: 'word',
    title: 'Договор поставки',
    pinned: true,
    updatedAt: '2026-12-29T10:00:00.000Z',
    wordPayload: { html: '<p>Версия 1</p>', plainText: 'Версия 1' },
  });
  const second = createLibraryEntry({
    id: 'doc-2',
    module: 'excel',
    title: 'Бюджет Q4',
    updatedAt: '2026-12-29T11:00:00.000Z',
    excelPayload: { sheets: [{ id: 's1', name: 'Бюджет', grid: { A1: 'Итого', B1: '100' } }] },
  });

  let list = upsertLibraryEntry([], first);
  list = upsertLibraryEntry(list, second);
  assert.equal(list.length, 2);
  assert.equal(list[0].id, 'doc-1'); // Pinned stays on top

  // Upsert same title & module updates payload without duplicating
  const updatedFirst = createLibraryEntry({
    module: 'word',
    title: 'договор поставки',
    updatedAt: '2026-12-29T12:00:00.000Z',
    wordPayload: { html: '<p>Версия 2 обновлённая</p>', plainText: 'Версия 2 обновлённая' },
  });
  list = upsertLibraryEntry(list, updatedFirst);
  assert.equal(list.length, 2);
  assert.equal(list[0].id, 'doc-1');
  assert.equal(list[0].pinned, true);
  assert.ok(list[0].preview.includes('Версия 2'));
});

test('documentLibrary: pin, rename, duplicate, filter, and delete work cleanly', () => {
  const d1 = createLibraryEntry({
    id: 'w1',
    module: 'word',
    title: 'Спецификация',
    updatedAt: '2026-12-29T10:00:00.000Z',
    wordPayload: { html: '<p>Текст спецификации</p>', plainText: 'Текст спецификации' },
  });
  const d2 = createLibraryEntry({
    id: 's1',
    module: 'powerpoint',
    title: 'Питч инвесторам',
    updatedAt: '2026-12-29T12:00:00.000Z',
    slidesPayload: { slides: [{ id: 'sl1', title: 'Титул', subtitle: '', body: '' }] },
  });

  let list = upsertLibraryEntry(upsertLibraryEntry([], d1), d2);
  assert.equal(list[0].id, 's1'); // newer first

  list = togglePinEntry(list, 'w1');
  assert.equal(list[0].id, 'w1'); // pinned floats to top

  list = renameLibraryEntry(list, 'w1', 'Спецификация v2');
  assert.equal(list.find((x) => x.id === 'w1')?.title, 'Спецификация v2');

  list = duplicateLibraryEntry(list, 's1');
  assert.equal(list.length, 3);
  assert.ok(list.some((x) => x.title === 'Питч инвесторам (копия)'));

  const filteredSlides = filterLibraryEntries(list, { module: 'powerpoint', query: 'копия' });
  assert.equal(filteredSlides.length, 1);

  list = deleteLibraryEntry(list, 'w1');
  assert.equal(list.length, 2);
  assert.equal(list.find((x) => x.id === 'w1'), undefined);
});

test('documentLibrary: formatRelativeTimeRu formats timestamps accurately', () => {
  const now = Date.parse('2026-12-30T12:00:00.000Z');
  assert.equal(formatRelativeTimeRu('2026-12-30T11:59:40.000Z', now), 'Только что');
  assert.equal(formatRelativeTimeRu('2026-12-30T11:45:00.000Z', now), '15 мин назад');
  assert.equal(formatRelativeTimeRu('2026-12-30T09:00:00.000Z', now), '3 ч назад');
  assert.equal(formatRelativeTimeRu('2026-12-28T12:00:00.000Z', now), '2 дн назад');
});
