import test from 'node:test';
import assert from 'node:assert/strict';
import { ARCHITECTURE_PRESETS, GITHUB_DONORS } from '../data/donorCatalog';
import {
  buildDefaultTzSections,
  calculateStackCoverage,
  compileTzToHtml,
  compileTzToMarkdown,
  countTzMetrics,
  filterDonors,
  formatFileSize,
  getMimeFriendlyLabel,
} from './tzBuilder';
import { buildDriveQuery } from '../services/googleDrive';

test('filterDonors filters by category and search query accurately', () => {
  const excelDonors = filterDonors(GITHUB_DONORS, 'excel', '');
  assert.ok(excelDonors.length >= 2);
  assert.ok(excelDonors.every((d) => d.category === 'excel'));

  const univerMatch = filterDonors(GITHUB_DONORS, 'all', 'dream-num/univer');
  assert.equal(univerMatch.length, 1);
  assert.equal(univerMatch[0].id, 'univer');
});

test('calculateStackCoverage detects covered and missing office subsystems', () => {
  const recommended = ARCHITECTURE_PRESETS[0];
  const selected = GITHUB_DONORS.filter((d) => recommended.donorIds.includes(d.id));
  const coverage = calculateStackCoverage(selected);

  assert.equal(coverage.length, 6);
  assert.ok(coverage.every((c) => c.covered), 'Recommended preset should cover all 6 core subsystems');

  const partial = GITHUB_DONORS.filter((d) => d.id === 'univer');
  const partialCoverage = calculateStackCoverage(partial);
  const excelBucket = partialCoverage.find((c) => c.key === 'excel');
  const pptBucket = partialCoverage.find((c) => c.key === 'powerpoint');
  assert.equal(excelBucket?.covered, true);
  assert.equal(pptBucket?.covered, false);
});

test('buildDefaultTzSections includes all 10 core sections and dynamically embeds donors + OmniCore analysis', () => {
  const preset = ARCHITECTURE_PRESETS[0];
  const donors = GITHUB_DONORS.filter((d) => preset.donorIds.includes(d.id));

  const baseSections = buildDefaultTzSections(donors, preset, null);
  assert.equal(baseSections.length, 10);
  assert.ok(baseSections[1].content.includes('dream-num/univer'));
  assert.ok(baseSections[2].content.includes('MS Office'));
  assert.ok(baseSections[4].content.includes('Yjs'));
  assert.ok(baseSections[5].content.includes('Google Drive Revisions'));

  const enrichedSections = buildDefaultTzSections(donors, preset, {
    summary: 'Омникор построен на React + Node.js с модульным хранилищем знаний.',
    detectedStack: ['React', 'TypeScript', 'Google Drive'],
    recommendedPreset: 'web-frankenstein',
    presetRationale: 'Полная совместимость со стеком TypeScript.',
    integrationPoints: [
      { area: 'Сквозной поиск', approach: 'Индексация через Worker', donorSource: 'Univer' },
    ],
    risks: [{ risk: 'Размер бандла', mitigation: 'Ленивая загрузка вкладок' }],
    customFeaturesForOmniCore: ['Быстрая вставка задач Омникора в Word'],
    tailoredSectionAddendum: '### Специфика Омникора\nПодключение через модуль WorkspaceTab.',
  });
  assert.equal(enrichedSections.length, 11);
  assert.ok(enrichedSections[10].content.includes('WorkspaceTab'));
});

test('compileTzToMarkdown, compileTzToHtml, and countTzMetrics produce valid outputs', () => {
  const preset = ARCHITECTURE_PRESETS[0];
  const donors = GITHUB_DONORS.filter((d) => preset.donorIds.includes(d.id));
  const sections = buildDefaultTzSections(donors, preset);

  const metrics = countTzMetrics(sections);
  assert.equal(metrics.sectionCount, 10);
  assert.ok(metrics.wordCount > 400);
  assert.ok(metrics.estimatedPages >= 2);

  const md = compileTzToMarkdown(sections, {
    projectName: 'OmniOffice для Омникор',
    presetName: preset.name,
    donorNames: donors.map((d) => d.name),
    generatedAt: '28.12.2026',
  });
  assert.ok(md.startsWith('# Техническое задание: OmniOffice для Омникор'));
  assert.ok(md.includes('## 1. Общие сведения'));

  const html = compileTzToHtml(sections, {
    projectName: 'OmniOffice <Test>',
    presetName: preset.name,
    donorNames: donors.map((d) => d.name),
    generatedAt: '28.12.2026',
  });
  assert.ok(html.includes('OmniOffice &lt;Test&gt;'));
  assert.ok(html.includes('<!doctype html>'));
});

test('buildDriveQuery and file formatters handle edge cases cleanly', () => {
  const omniQuery = buildDriveQuery({ onlyOmniCoreHint: true });
  assert.ok(omniQuery.includes('trashed = false'));
  assert.ok(omniQuery.includes("name contains 'Омникор'"));

  const folderQuery = buildDriveQuery({ folderId: 'folder_123', searchQuery: "ТЗ 'v2'" });
  assert.ok(folderQuery.includes("'folder_123' in parents"));
  assert.ok(folderQuery.includes("name contains 'ТЗ \\'v2\\''"));

  assert.equal(formatFileSize('2048'), '2.0 КБ');
  assert.equal(formatFileSize(undefined), '—');
  assert.equal(
    getMimeFriendlyLabel('application/vnd.google-apps.document'),
    'Google Документ'
  );
});
