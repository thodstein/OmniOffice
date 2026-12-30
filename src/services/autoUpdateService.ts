import { isNativeTauriRuntime } from './nativeBridge';

export const APP_VERSION = '2.1.0';
const AUTO_UPDATE_STORAGE_KEY = 'omnioffice_autoupdate_v1';
const GITHUB_REPO_RE = /^[A-Za-z0-9._-]{1,64}\/[A-Za-z0-9._-]{1,64}$/;

export function parseSha256Sums(raw: string): Record<string, string> {
  const out: Record<string, string> = {};
  for (const line of (raw || '').split(/\r?\n/)) {
    const m = line.trim().match(/^([a-fA-F0-9]{64})\s+\*?(.+)$/);
    if (m) out[m[2].trim()] = m[1].toLowerCase();
  }
  return out;
}

export async function computeSha256Hex(buffer: ArrayBuffer): Promise<string> {
  const digest = await crypto.subtle.digest('SHA-256', buffer);
  return Array.from(new Uint8Array(digest))
    .map((b) => b.toString(16).padStart(2, '0'))
    .join('');
}

export async function verifyBufferSha256(
  buffer: ArrayBuffer,
  expectedHex: string
): Promise<boolean> {
  const clean = (expectedHex || '').trim().toLowerCase();
  if (!/^[a-f0-9]{64}$/.test(clean)) return false;
  const actual = await computeSha256Hex(buffer);
  return actual === clean;
}

export interface ReleaseAssetInfo {
  name: string;
  size: number;
  downloadUrl: string;
  contentType: string;
}

export interface GitHubReleaseInfo {
  repo: string;
  tagName: string;
  version: string;
  name: string;
  notes: string;
  publishedAt: string;
  htmlUrl: string;
  prerelease: boolean;
  assets: ReleaseAssetInfo[];
}

export interface AutoUpdateSettings {
  githubRepo: string;
  autoCheckOnLaunch: boolean;
  lastCheckedAt: string | null;
  skippedVersion: string | null;
}

export interface UpdateCheckOutcome {
  status: 'up-to-date' | 'update-available' | 'no-repo' | 'error';
  currentVersion: string;
  latestRelease?: GitHubReleaseInfo;
  recommendedAsset?: ReleaseAssetInfo | null;
  error?: string;
}

export function normalizeGitHubRepo(input: string): string | null {
  const cleaned = (input || '')
    .trim()
    .replace(/^https?:\/\/github\.com\//i, '')
    .replace(/\.git$/i, '')
    .replace(/\/.*?(?=\/|$)/, (m) => m)
    .replace(/\/+$/, '');
  const parts = cleaned.split('/').filter(Boolean);
  if (parts.length < 2) return null;
  const candidate = `${parts[0]}/${parts[1]}`;
  return GITHUB_REPO_RE.test(candidate) ? candidate : null;
}

export function compareSemver(a: string, b: string): number {
  const parse = (v: string) =>
    v
      .trim()
      .replace(/^v/i, '')
      .split('-')[0]
      .split('.')
      .map((n) => {
        const num = Number.parseInt(n, 10);
        return Number.isFinite(num) ? num : 0;
      });
  const pa = parse(a);
  const pb = parse(b);
  const len = Math.max(pa.length, pb.length, 3);
  for (let i = 0; i < len; i++) {
    const da = pa[i] ?? 0;
    const db = pb[i] ?? 0;
    if (da > db) return 1;
    if (da < db) return -1;
  }
  return 0;
}

export function isNewerVersion(latest: string, current: string): boolean {
  return compareSemver(latest, current) > 0;
}

export function isSafeGitHubUrl(url: string): boolean {
  try {
    const parsed = new URL(url);
    return (
      parsed.protocol === 'https:' &&
      (parsed.hostname === 'github.com' ||
        parsed.hostname === 'objects.githubusercontent.com' ||
        parsed.hostname === 'release-assets.githubusercontent.com')
    );
  } catch {
    return false;
  }
}

export function pickPlatformAsset(
  assets: ReleaseAssetInfo[],
  targetOs: 'windows' | 'android' | 'other'
): ReleaseAssetInfo | null {
  if (!assets || assets.length === 0) return null;
  if (targetOs === 'android') {
    return (
      assets.find((a) => a.name.toLowerCase().endsWith('.apk') && isSafeGitHubUrl(a.downloadUrl)) ||
      null
    );
  }
  if (targetOs === 'windows') {
    return (
      assets.find((a) => a.name.toLowerCase().endsWith('.exe') && isSafeGitHubUrl(a.downloadUrl)) ||
      assets.find((a) => a.name.toLowerCase().endsWith('.msi') && isSafeGitHubUrl(a.downloadUrl)) ||
      null
    );
  }
  return assets.find((a) => isSafeGitHubUrl(a.downloadUrl)) || null;
}

export function detectClientOs(): 'windows' | 'android' | 'other' {
  if (typeof navigator === 'undefined') return 'other';
  const ua = navigator.userAgent || '';
  if (/Android/i.test(ua)) return 'android';
  if (/Windows/i.test(ua)) return 'windows';
  return 'other';
}

export function loadAutoUpdateSettings(): AutoUpdateSettings {
  const defaults: AutoUpdateSettings = {
    githubRepo: 'thodstein/OmniOffice',
    autoCheckOnLaunch: true,
    lastCheckedAt: null,
    skippedVersion: null,
  };
  try {
    const raw = localStorage.getItem(AUTO_UPDATE_STORAGE_KEY);
    if (!raw) return defaults;
    const parsed = JSON.parse(raw) as Partial<AutoUpdateSettings>;
    return {
      githubRepo:
        typeof parsed.githubRepo === 'string' && parsed.githubRepo.trim()
          ? parsed.githubRepo
          : 'thodstein/OmniOffice',
      autoCheckOnLaunch:
        typeof parsed.autoCheckOnLaunch === 'boolean' ? parsed.autoCheckOnLaunch : true,
      lastCheckedAt: typeof parsed.lastCheckedAt === 'string' ? parsed.lastCheckedAt : null,
      skippedVersion: typeof parsed.skippedVersion === 'string' ? parsed.skippedVersion : null,
    };
  } catch {
    return defaults;
  }
}

export function saveAutoUpdateSettings(settings: AutoUpdateSettings): void {
  try {
    localStorage.setItem(AUTO_UPDATE_STORAGE_KEY, JSON.stringify(settings));
  } catch {
    // ignore storage quota errors
  }
}

export async function getCurrentAppVersion(): Promise<string> {
  if (isNativeTauriRuntime() && window.__TAURI_INTERNALS__) {
    try {
      const meta = await window.__TAURI_INTERNALS__.invoke<{ currentVersion?: string }>(
        'get_app_update_meta_native'
      );
      if (meta?.currentVersion) return meta.currentVersion;
    } catch {
      // fall back to bundled version
    }
  }
  return APP_VERSION;
}

export async function checkForGitHubUpdate(rawRepo: string): Promise<UpdateCheckOutcome> {
  const currentVersion = await getCurrentAppVersion();
  const repo = normalizeGitHubRepo(rawRepo);
  if (!repo) {
    return {
      status: 'no-repo',
      currentVersion,
      error: 'Укажите ваш репозиторий GitHub в формате owner/repo (например: myuser/omnioffice).',
    };
  }

  try {
    let release: GitHubReleaseInfo | null = null;

    // Prefer our SSRF-safe server proxy in web mode to avoid CORS/rate-limit glitches
    if (!isNativeTauriRuntime()) {
      const resp = await fetch(`/api/releases/latest?repo=${encodeURIComponent(repo)}`);
      const payload = (await resp.json().catch(() => ({}))) as Partial<GitHubReleaseInfo> & {
        found?: boolean;
        message?: string;
        error?: string;
      };
      if (!resp.ok) {
        return {
          status: 'error',
          currentVersion,
          error: payload.error || `Не удалось проверить обновления (HTTP ${resp.status}).`,
        };
      }
      if (payload.found === false) {
        return {
          status: 'up-to-date',
          currentVersion,
          error: payload.message,
        };
      }
      release = payload as GitHubReleaseInfo;
    } else {
      const resp = await fetch(`https://api.github.com/repos/${repo}/releases/latest`, {
        headers: { Accept: 'application/vnd.github+json' },
      });
      if (!resp.ok) {
        return {
          status: 'error',
          currentVersion,
          error:
            resp.status === 404
              ? `В репозитории ${repo} пока нет опубликованных релизов.`
              : `GitHub API вернул статус ${resp.status}.`,
        };
      }
      const data = (await resp.json()) as {
        tag_name?: string;
        name?: string;
        body?: string;
        published_at?: string;
        html_url?: string;
        prerelease?: boolean;
        assets?: Array<{
          name?: string;
          size?: number;
          browser_download_url?: string;
          content_type?: string;
        }>;
      };
      release = {
        repo,
        tagName: data.tag_name || '',
        version: (data.tag_name || '').replace(/^v/i, ''),
        name: data.name || data.tag_name || 'Release',
        notes: data.body || '',
        publishedAt: data.published_at || '',
        htmlUrl:
          typeof data.html_url === 'string' && isSafeGitHubUrl(data.html_url)
            ? data.html_url
            : `https://github.com/${repo}/releases`,
        prerelease: Boolean(data.prerelease),
        assets: Array.isArray(data.assets)
          ? data.assets
              .filter(
                (a) =>
                  typeof a.name === 'string' &&
                  typeof a.browser_download_url === 'string' &&
                  isSafeGitHubUrl(a.browser_download_url)
              )
              .map((a) => ({
                name: String(a.name),
                size: Number(a.size || 0),
                downloadUrl: String(a.browser_download_url),
                contentType: String(a.content_type || ''),
              }))
          : [],
      };
    }

    const os = detectClientOs();
    const recommendedAsset = pickPlatformAsset(release.assets || [], os);
    const newer = Boolean(release.version && isNewerVersion(release.version, currentVersion));

    return {
      status: newer ? 'update-available' : 'up-to-date',
      currentVersion,
      latestRelease: release,
      recommendedAsset,
    };
  } catch (err) {
    return {
      status: 'error',
      currentVersion,
      error: err instanceof Error ? err.message : 'Сетевая ошибка при проверке обновлений.',
    };
  }
}

export async function fetchReleaseSha256Sums(
  assets: ReleaseAssetInfo[]
): Promise<Record<string, string>> {
  const sumsAsset = assets.find((a) => a.name === 'SHA256SUMS.txt' && isSafeGitHubUrl(a.downloadUrl));
  if (!sumsAsset) return {};
  try {
    const endpoint = isNativeTauriRuntime()
      ? sumsAsset.downloadUrl
      : `/api/releases/sha256sums?url=${encodeURIComponent(sumsAsset.downloadUrl)}`;
    const res = await fetch(endpoint);
    if (!res.ok) return {};
    const text = await res.text();
    return parseSha256Sums(text);
  } catch {
    return {};
  }
}

export async function verifyNativeOrWebSha256(
  buffer: ArrayBuffer,
  expectedHex: string
): Promise<boolean> {
  if (isNativeTauriRuntime() && window.__TAURI_INTERNALS__) {
    try {
      const arr = Array.from(new Uint8Array(buffer));
      return await window.__TAURI_INTERNALS__.invoke<boolean>('verify_sha256_native', {
        bytes: arr,
        expectedHex,
      });
    } catch {
      // fall back to WebCrypto below
    }
  }
  return verifyBufferSha256(buffer, expectedHex);
}

export async function runNativeWindowsSilentUpdate(): Promise<{
  triggered: boolean;
  message: string;
}> {
  if (!isNativeTauriRuntime() || !window.__TAURI_INTERNALS__) {
    return {
      triggered: false,
      message: 'Тихое автообновление без переустановки активно внутри установленного Windows (.exe) или Android (.apk) приложения.',
    };
  }
  try {
    const updateMeta = await window.__TAURI_INTERNALS__.invoke<{
      rid?: number;
      version?: string;
    } | null>('plugin:updater|check');
    if (!updateMeta || typeof updateMeta.rid !== 'number') {
      return {
        triggered: false,
        message: 'Подписанный манифест latest.json не вернул нового обновления для тихой установки.',
      };
    }
    await window.__TAURI_INTERNALS__.invoke<void>('plugin:updater|download_and_install', {
      rid: updateMeta.rid,
    });
    await window.__TAURI_INTERNALS__.invoke<void>('plugin:process|restart');
    return {
      triggered: true,
      message: `Обновление v${updateMeta.version ?? ''} установлено — перезапуск...`,
    };
  } catch (err) {
    return {
      triggered: false,
      message:
        err instanceof Error
          ? `Тихое обновление через updater: ${err.message}`
          : 'Не удалось выполнить тихое обновление через tauri-plugin-updater.',
    };
  }
}

export interface GitHubWorkflowFileItem {
  path: string;
  name: string;
  content: string;
}

export async function fetchGitHubWorkflowFiles(): Promise<GitHubWorkflowFileItem[]> {
  try {
    const res = await fetch('/api/github-workflows');
    if (!res.ok) return [];
    const json = (await res.json()) as { files?: GitHubWorkflowFileItem[] };
    return Array.isArray(json.files) ? json.files : [];
  } catch {
    return [];
  }
}

export function getGitHubReleasesPageUrl(rawRepo: string): string | null {
  const repo = normalizeGitHubRepo(rawRepo);
  return repo ? `https://github.com/${repo}/releases` : null;
}

export function getGitHubActionsPageUrl(rawRepo: string): string | null {
  const repo = normalizeGitHubRepo(rawRepo);
  return repo ? `https://github.com/${repo}/actions` : null;
}
