import type { ExcelSheetData, SlideDocumentItem } from '../utils/openXmlCodecs';
import type { ArchitecturePresetId, TzSection } from '../types/office';

export interface ReviewCommentItem {
  id: string;
  docType: 'word' | 'excel' | 'powerpoint';
  author: string;
  text: string;
  createdAt: string;
  resolved: boolean;
}

export interface WebDavConfig {
  endpointUrl: string;
  username: string;
  remoteFolder: string;
}

export interface PersistedOfficeWorkspace {
  version: 2;
  wordTitle: string;
  wordText: string;
  wordFontFamily: string;
  wordFontSize: number;
  wordOrientation: 'portrait' | 'landscape';
  wordMargin: 'normal' | 'narrow' | 'wide';
  wordHeaderText: string;
  excelTitle: string;
  excelSheets: ExcelSheetData[];
  activeSheetId: string;
  excelNumberFormat: 'general' | 'rub' | 'percent';
  slidesTitle: string;
  slides: SlideDocumentItem[];
  slideTheme: 'cobalt' | 'slate' | 'warm';
  slideAspect: '16:9' | '4:3';
  comments: ReviewCommentItem[];
  webDav: WebDavConfig;
  updatedAt: string;
}

export interface PersistedStudioState {
  activePresetId: ArchitecturePresetId;
  selectedDonorIds: string[];
  tzSections?: TzSection[];
}

export interface IStorageAdapter {
  readonly id: string;
  readonly label: string;
  saveFile(filename: string, content: Blob | string, mimeType?: string): Promise<{ ok: boolean; detail: string }>;
  loadFile(filename: string): Promise<string | null>;
}

const OFFICE_WORKSPACE_KEY = 'omnioffice_workspace_docs_v2';
const STUDIO_STATE_KEY = 'omnioffice_studio_state_v2';

export function loadPersistedOfficeWorkspace(): Partial<PersistedOfficeWorkspace> | null {
  try {
    const raw = localStorage.getItem(OFFICE_WORKSPACE_KEY);
    if (!raw) return null;
    const parsed = JSON.parse(raw) as Partial<PersistedOfficeWorkspace>;
    return parsed && typeof parsed === 'object' ? parsed : null;
  } catch {
    return null;
  }
}

export function savePersistedOfficeWorkspace(state: PersistedOfficeWorkspace): void {
  try {
    localStorage.setItem(OFFICE_WORKSPACE_KEY, JSON.stringify(state));
  } catch {
    // Ignore storage quota errors gracefully
  }
}

export function clearPersistedOfficeWorkspace(): void {
  try {
    localStorage.removeItem(OFFICE_WORKSPACE_KEY);
  } catch {
    // ignore
  }
}

export function loadPersistedStudioState(): PersistedStudioState | null {
  try {
    const raw = localStorage.getItem(STUDIO_STATE_KEY);
    if (!raw) return null;
    const parsed = JSON.parse(raw) as PersistedStudioState;
    if (!parsed || typeof parsed !== 'object' || !Array.isArray(parsed.selectedDonorIds)) {
      return null;
    }
    return parsed;
  } catch {
    return null;
  }
}

export function savePersistedStudioState(state: PersistedStudioState): void {
  try {
    localStorage.setItem(STUDIO_STATE_KEY, JSON.stringify(state));
  } catch {
    // ignore quota error
  }
}

/**
 * Pure Local-First storage adapter (zero Google Services dependency).
 * Works identically on Windows Desktop, Android Mobile, and offline browsers.
 */
export class LocalFirstStorageAdapter implements IStorageAdapter {
  readonly id = 'local-first';
  readonly label = 'Локальное хранилище устройства (без Google)';

  async saveFile(filename: string, content: Blob | string): Promise<{ ok: boolean; detail: string }> {
    const text = typeof content === 'string' ? content : await content.text();
    try {
      localStorage.setItem(`omnioffice_file_${filename}`, text);
      return { ok: true, detail: `Сохранено локально: ${filename}` };
    } catch {
      return { ok: false, detail: 'Превышен лимит локального хранилища браузера.' };
    }
  }

  async loadFile(filename: string): Promise<string | null> {
    try {
      return localStorage.getItem(`omnioffice_file_${filename}`);
    } catch {
      return null;
    }
  }
}

/**
 * Real WebDAV / Nextcloud / Syncthing-HTTP adapter (zero Google dependency).
 * Credentials (password/app-token) are passed only per-request in memory and never persisted.
 */
export class WebDavSyncAdapter implements IStorageAdapter {
  readonly id = 'webdav';
  readonly label = 'WebDAV / Nextcloud / Собственный сервер';
  private readonly endpointUrl: string;
  private readonly remoteFolder: string;
  private readonly authHeader: string | null;

  constructor(config: WebDavConfig, passwordInMemory?: string) {
    this.endpointUrl = config.endpointUrl.replace(/\/+$/, '');
    this.remoteFolder = (config.remoteFolder || 'OmniOffice').replace(/^\/+|\/+$/g, '');
    if (config.username && passwordInMemory) {
      this.authHeader = `Basic ${btoa(unescape(encodeURIComponent(`${config.username}:${passwordInMemory}`)))}`;
    } else {
      this.authHeader = null;
    }
  }

  private buildUrl(filename: string): string {
    return `${this.endpointUrl}/${encodeURIComponent(this.remoteFolder)}/${encodeURIComponent(filename)}`;
  }

  async saveFile(
    filename: string,
    content: Blob | string,
    mimeType = 'application/octet-stream'
  ): Promise<{ ok: boolean; detail: string }> {
    if (!this.endpointUrl) {
      return { ok: false, detail: 'Укажите URL WebDAV-сервера (например, Nextcloud).' };
    }

    const headers: Record<string, string> = {
      'Content-Type': mimeType,
    };
    if (this.authHeader) {
      headers.Authorization = this.authHeader;
    }

    const res = await fetch(this.buildUrl(filename), {
      method: 'PUT',
      headers,
      body: content,
    });

    if (!res.ok) {
      throw new Error(`WebDAV ответил статусом ${res.status} (${res.statusText || 'ошибка'})`);
    }

    return {
      ok: true,
      detail: `Файл ${filename} загружен по WebDAV в /${this.remoteFolder}/`,
    };
  }

  async loadFile(filename: string): Promise<string | null> {
    if (!this.endpointUrl) return null;
    const headers: Record<string, string> = {};
    if (this.authHeader) {
      headers.Authorization = this.authHeader;
    }
    const res = await fetch(this.buildUrl(filename), {
      method: 'GET',
      headers,
    });
    if (res.status === 404) return null;
    if (!res.ok) {
      throw new Error(`WebDAV чтение не удалось (${res.status})`);
    }
    return res.text();
  }
}
