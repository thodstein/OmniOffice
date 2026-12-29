export type RibbonTabId =
  | 'home'
  | 'drive'
  | 'donors'
  | 'tz'
  | 'prototype'
  | 'versions';

export type OfficeAppMode = 'word' | 'excel' | 'powerpoint' | 'omnicore';

export type DonorCategory =
  | 'word'
  | 'excel'
  | 'powerpoint'
  | 'ooxml'
  | 'collab'
  | 'shell'
  | 'pdf';

export type ArchitecturePresetId = 'web-frankenstein' | 'ooxml-heavy' | 'local-hybrid';

export interface GitHubDonor {
  id: string;
  name: string;
  repo: string;
  url: string;
  category: DonorCategory;
  categoryLabel: string;
  license: string;
  starsApprox: string;
  language: string;
  extractableParts: string[];
  strengths: string[];
  caveats: string[];
  roleInFrankenstein: string;
  integrationDifficulty: 'Низкая' | 'Средняя' | 'Высокая';
}

export interface ArchitecturePreset {
  id: ArchitecturePresetId;
  name: string;
  subtitle: string;
  summary: string;
  donorIds: string[];
  ooxmlFidelity: string;
  bundleWeight: string;
  offlineSupport: string;
  bestFor: string;
}

export interface TzSection {
  id: string;
  number: string;
  title: string;
  summary: string;
  content: string;
  tags: string[];
}

export interface DriveFileItem {
  id: string;
  name: string;
  mimeType: string;
  modifiedTime?: string;
  size?: string;
  parents?: string[];
  webViewLink?: string;
  owners?: Array<{ displayName?: string; emailAddress?: string }>;
}

export interface DriveRevisionItem {
  id: string;
  modifiedTime: string;
  size?: string;
  keepForever?: boolean;
  originalFilename?: string;
  lastModifyingUser?: {
    displayName?: string;
    emailAddress?: string;
  };
}

export interface LoadedDriveContextFile {
  id: string;
  name: string;
  mimeType: string;
  modifiedTime?: string;
  content: string;
  truncated: boolean;
}

export interface OmniCoreAnalysisResult {
  summary: string;
  detectedStack: string[];
  recommendedPreset: ArchitecturePresetId;
  presetRationale: string;
  integrationPoints: Array<{
    area: string;
    approach: string;
    donorSource: string;
  }>;
  risks: Array<{
    risk: string;
    mitigation: string;
  }>;
  customFeaturesForOmniCore: string[];
  tailoredSectionAddendum: string;
}

export interface DonorSearchResult {
  answer: string;
  sources: Array<{ url: string; title?: string }>;
}
