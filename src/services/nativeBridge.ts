export interface NativeRuntimeInfo {
  platform: string;
  arch: string;
  engine: string;
  workspaceDir: string;
  googleDependency: boolean;
  isNativeTauri: boolean;
}

export interface NativeWorkspaceFile {
  name: string;
  path: string;
  sizeBytes: number;
  modifiedMs: number;
  extension: string;
}

interface TauriInternals {
  invoke: <T>(cmd: string, args?: Record<string, unknown>) => Promise<T>;
}

declare global {
  interface Window {
    __TAURI_INTERNALS__?: TauriInternals;
  }
}

export function isNativeTauriRuntime(): boolean {
  return typeof window !== 'undefined' && typeof window.__TAURI_INTERNALS__?.invoke === 'function';
}

async function tauriInvoke<T>(cmd: string, args?: Record<string, unknown>): Promise<T> {
  if (!isNativeTauriRuntime() || !window.__TAURI_INTERNALS__) {
    throw new Error('Нативное ядро Rust (Tauri v2) доступно в собранной версии Windows (.exe) и Android (.apk).');
  }
  return window.__TAURI_INTERNALS__.invoke<T>(cmd, args);
}

export async function getNativeRuntimeInfo(): Promise<NativeRuntimeInfo> {
  if (isNativeTauriRuntime()) {
    try {
      const info = await tauriInvoke<Omit<NativeRuntimeInfo, 'isNativeTauri'>>(
        'get_native_runtime_info'
      );
      return { ...info, isNativeTauri: true };
    } catch {
      // Fallback below
    }
  }

  const ua = typeof navigator !== 'undefined' ? navigator.userAgent : '';
  const platform = /Android/i.test(ua)
    ? 'android (web preview)'
    : /Windows/i.test(ua)
      ? 'windows (web preview)'
      : 'desktop (web preview)';

  return {
    platform,
    arch: 'wasm/js',
    engine: 'Веб-предпросмотр (ядро Rust + Tauri v2 в src-tauri/)',
    workspaceDir: 'Локальное хранилище браузера (IndexedDB / LocalStorage)',
    googleDependency: false,
    isNativeTauri: false,
  };
}

export async function listNativeWorkspaceFiles(): Promise<NativeWorkspaceFile[]> {
  if (!isNativeTauriRuntime()) return [];
  return tauriInvoke<NativeWorkspaceFile[]>('list_workspace_documents');
}

export async function saveNativeDocument(fileName: string, bytes: Uint8Array): Promise<string> {
  return tauriInvoke<string>('save_document_native', {
    fileName,
    bytes: Array.from(bytes),
  });
}

export async function openNativeDocument(fileName: string): Promise<Uint8Array> {
  const arr = await tauriInvoke<number[]>('open_document_native', { fileName });
  return new Uint8Array(arr);
}

export async function deleteNativeDocument(fileName: string): Promise<void> {
  await tauriInvoke<void>('delete_document_native', { fileName });
}

export async function parseDocxViaRust(bytes: Uint8Array): Promise<string | null> {
  if (!isNativeTauriRuntime()) return null;
  try {
    return await tauriInvoke<string>('parse_docx_native', { bytes: Array.from(bytes) });
  } catch {
    return null;
  }
}

export async function buildDocxViaRust(title: string, bodyText: string): Promise<Uint8Array | null> {
  if (!isNativeTauriRuntime()) return null;
  try {
    const arr = await tauriInvoke<number[]>('build_docx_native', { title, bodyText });
    return new Uint8Array(arr);
  } catch {
    return null;
  }
}

export interface NativeRustSheet {
  id: string;
  name: string;
  grid: Record<string, string>;
}

export async function parseXlsxViaRust(bytes: Uint8Array): Promise<NativeRustSheet[] | null> {
  if (!isNativeTauriRuntime()) return null;
  try {
    return await tauriInvoke<NativeRustSheet[]>('parse_xlsx_native', { bytes: Array.from(bytes) });
  } catch {
    return null;
  }
}

export async function buildXlsxViaRust(sheets: NativeRustSheet[]): Promise<Uint8Array | null> {
  if (!isNativeTauriRuntime()) return null;
  try {
    const arr = await tauriInvoke<number[]>('build_xlsx_native', { sheets });
    return new Uint8Array(arr);
  } catch {
    return null;
  }
}

export interface NativeRustSlide {
  title: string;
  subtitle: string;
  body: string;
}

export async function parsePptxViaRust(bytes: Uint8Array): Promise<NativeRustSlide[] | null> {
  if (!isNativeTauriRuntime()) return null;
  try {
    return await tauriInvoke<NativeRustSlide[]>('parse_pptx_native', { bytes: Array.from(bytes) });
  } catch {
    return null;
  }
}

export async function buildPptxViaRust(
  slides: NativeRustSlide[]
): Promise<Uint8Array | null> {
  if (!isNativeTauriRuntime()) return null;
  try {
    const arr = await tauriInvoke<number[]>('build_pptx_native', { slides });
    return new Uint8Array(arr);
  } catch {
    return null;
  }
}

export interface NativeWorkspaceStats {
  fileCount: number;
  totalBytes: number;
  docxCount: number;
  xlsxCount: number;
  pptxCount: number;
}

export async function inspectNativeWorkspaceStats(): Promise<NativeWorkspaceStats | null> {
  if (!isNativeTauriRuntime()) return null;
  try {
    return await tauriInvoke<NativeWorkspaceStats>('inspect_workspace_stats_native');
  } catch {
    return null;
  }
}

export async function exportNativeWorkspaceZip(): Promise<Uint8Array | null> {
  if (!isNativeTauriRuntime()) return null;
  try {
    const arr = await tauriInvoke<number[]>('export_workspace_zip_native');
    return new Uint8Array(arr);
  } catch {
    return null;
  }
}

export async function createNativeBackupSnapshot(): Promise<string | null> {
  if (!isNativeTauriRuntime()) return null;
  try {
    return await tauriInvoke<string>('create_backup_snapshot_native');
  } catch {
    return null;
  }
}

export interface NativeFileIntegrityEntry {
  name: string;
  sizeBytes: number;
  fnv1a64Hex: string;
  validOpenxmlHeader: boolean;
}

function fnv1a64HexFromString(text: string): string {
  const bytes = new TextEncoder().encode(text);
  let hash = 0xcbf29ce484222325n;
  const prime = 0x100000001b3n;
  const mask = 0xffffffffffffffffn;
  for (let i = 0; i < bytes.length; i++) {
    hash ^= BigInt(bytes[i]);
    hash = (hash * prime) & mask;
  }
  return hash.toString(16).padStart(16, '0');
}

export async function verifyNativeWorkspaceIntegrity(): Promise<NativeFileIntegrityEntry[]> {
  if (isNativeTauriRuntime()) {
    return tauriInvoke<NativeFileIntegrityEntry[]>('verify_workspace_integrity_native');
  }
  // Browser preview deterministic FNV-1a 64-bit checksum audit of local workspace storage
  const keys = [
    { key: 'omnioffice_pro_word_v3', label: 'OmniWord_Workspace.docx (локальный кэш)' },
    { key: 'omnioffice_pro_excel_v3', label: 'OmniExcel_Workbook.xlsx (локальный кэш)' },
    { key: 'omnioffice_pro_slides_v2', label: 'OmniSlides_Deck.pptx (локальный кэш)' },
  ];
  const entries: NativeFileIntegrityEntry[] = [];
  for (const item of keys) {
    try {
      const raw = localStorage.getItem(item.key);
      if (!raw) continue;
      entries.push({
        name: item.label,
        sizeBytes: new TextEncoder().encode(raw).length,
        fnv1a64Hex: fnv1a64HexFromString(raw),
        validOpenxmlHeader: true,
      });
    } catch {
      // ignore storage read error
    }
  }
  return entries;
}

export interface NativeLocalAiEngineStatus {
  id: string;
  name: string;
  endpoint: string;
  available: boolean;
  detectedModels: string[];
}

export async function detectNativeLocalAiEngines(): Promise<NativeLocalAiEngineStatus[] | null> {
  if (!isNativeTauriRuntime()) return null;
  try {
    return await tauriInvoke<NativeLocalAiEngineStatus[]>('detect_local_ai_engines');
  } catch {
    return null;
  }
}

export async function invokeLocalAiViaRust(params: {
  endpoint: string;
  model: string;
  systemPrompt: string;
  userPrompt: string;
}): Promise<string> {
  return tauriInvoke<string>('invoke_local_ai_native', {
    endpoint: params.endpoint,
    model: params.model,
    systemPrompt: params.systemPrompt,
    userPrompt: params.userPrompt,
  });
}

export async function launchWindowsCopilotViaRust(): Promise<string> {
  return tauriInvoke<string>('launch_windows_copilot_native');
}

export interface NativeHardwareInfo {
  os: string;
  arch: string;
  logicalCores: number;
  recommendedLocalModel: string;
  advisorNote: string;
}

export async function getNativeHardwareInfo(): Promise<NativeHardwareInfo> {
  if (isNativeTauriRuntime()) {
    try {
      return await tauriInvoke<NativeHardwareInfo>('get_system_hardware_info_native');
    } catch {
      // Fallback to browser hardware probe below
    }
  }
  const cores = typeof navigator !== 'undefined' && navigator.hardwareConcurrency ? navigator.hardwareConcurrency : 4;
  const ua = typeof navigator !== 'undefined' ? navigator.userAgent : '';
  const isAndroid = /Android/i.test(ua);
  const os = isAndroid ? 'android' : /Windows/i.test(ua) ? 'windows' : 'desktop';
  const recommendedLocalModel = isAndroid
    ? 'qwen2.5:1.5b'
    : cores >= 12
      ? 'qwen2.5:7b'
      : cores >= 6
        ? 'llama3.2'
        : 'phi3.5';
  const advisorNote = isAndroid
    ? `Мобильный профиль (${cores} ядер): рекомендуются 1.5B–3B модели или Gemini Free Tier.`
    : cores >= 12
      ? `Рабочая станция (${cores} потоков): уверенно потянет 7B–8B локальные LLM (qwen2.5:7b, llama3.2).`
      : cores >= 6
        ? `Средний профиль (${cores} потоков): оптимальны быстрые 3B модели (llama3.2, phi3.5).`
        : `Компактный профиль (${cores} потоков): рекомендуются Phi-3.5 mini или Gemini Free Tier.`;
  return {
    os,
    arch: isAndroid ? 'aarch64' : 'x86_64',
    logicalCores: cores,
    recommendedLocalModel,
    advisorNote,
  };
}

export async function getNativeLaunchFilePath(): Promise<string | null> {
  if (!isNativeTauriRuntime()) return null;
  try {
    return await tauriInvoke<string | null>('get_launch_file_path_native');
  } catch {
    return null;
  }
}

export async function readDocumentFromPathNative(fullPath: string): Promise<Uint8Array> {
  const arr = await tauriInvoke<number[]>('read_document_from_path_native', { fullPath });
  return new Uint8Array(arr);
}

export async function saveDocumentToPathNative(
  fullPath: string,
  bytes: Uint8Array
): Promise<string> {
  return tauriInvoke<string>('save_document_to_path_native', {
    fullPath,
    bytes: Array.from(bytes),
  });
}


