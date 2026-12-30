/**
 * Pure helpers for WebDAV (Nextcloud / Yandex.Disk / NAS) and QR-code P2P/LAN sync.
 */

export interface WebDavFileItem {
  href: string;
  name: string;
  sizeBytes: number;
  lastModified: string;
  isCollection: boolean;
}

export interface WebDavPreset {
  id: string;
  label: string;
  defaultUrl: string;
  hint: string;
}

export const WEBDAV_PRESETS: WebDavPreset[] = [
  {
    id: 'yandex',
    label: 'Яндекс.Диск WebDAV',
    defaultUrl: 'https://webdav.yandex.ru/OmniOffice/',
    hint: 'Используйте пароль приложения из Яндекс ID (без привязки к Google).',
  },
  {
    id: 'nextcloud',
    label: 'Nextcloud / OwnCloud',
    defaultUrl: 'https://cloud.example.org/remote.php/dav/files/USER/OmniOffice/',
    hint: 'Замените cloud.example.org и USER на адрес вашего сервера Nextcloud.',
  },
  {
    id: 'nas',
    label: 'Локальный NAS / Synology',
    defaultUrl: 'http://192.168.1.10:5005/OmniOffice/',
    hint: 'Прямой обмен в домашней или корпоративной локальной сети.',
  },
];

const BLOCKED_METADATA_HOSTS = new Set([
  '169.254.169.254',
  'metadata.google.internal',
  'metadata.goog',
  '0.0.0.0',
]);

export function validateWebDavUrl(rawUrl: string): { ok: true; url: string } | { ok: false; error: string } {
  const trimmed = (rawUrl || '').trim();
  if (!trimmed) {
    return { ok: false, error: 'Укажите URL сервера WebDAV.' };
  }
  try {
    const parsed = new URL(trimmed);
    if (parsed.protocol !== 'https:' && parsed.protocol !== 'http:') {
      return { ok: false, error: 'Поддерживаются только протоколы https:// и http://.' };
    }
    const host = parsed.hostname.toLowerCase();
    if (BLOCKED_METADATA_HOSTS.has(host) || host.startsWith('169.254.')) {
      return { ok: false, error: 'Недопустимый системный адрес хоста.' };
    }
    return { ok: true, url: parsed.toString() };
  } catch {
    return { ok: false, error: 'Некорректный формат URL WebDAV.' };
  }
}

export function buildBasicAuthHeader(username: string, password: string): string {
  const raw = `${username}:${password}`;
  if (typeof Buffer !== 'undefined') {
    return `Basic ${Buffer.from(raw, 'utf8').toString('base64')}`;
  }
  const bytes = new TextEncoder().encode(raw);
  let bin = '';
  for (let i = 0; i < bytes.length; i++) bin += String.fromCharCode(bytes[i]);
  return `Basic ${btoa(bin)}`;
}

/**
 * Parses standard RFC 4918 WebDAV PROPFIND XML multistatus responses into file entries.
 */
export function parseWebDavPropfindXml(xml: string): WebDavFileItem[] {
  if (!xml) return [];
  const items: WebDavFileItem[] = [];
  const responseRegex = /<(?:[a-z0-9_-]+:)?response\b[^>]*>([\s\S]*?)<\/(?:[a-z0-9_-]+:)?response>/gi;
  let match: RegExpExecArray | null;

  while ((match = responseRegex.exec(xml)) !== null) {
    const block = match[1];
    const hrefMatch = block.match(/<(?:[a-z0-9_-]+:)?href\b[^>]*>([\s\S]*?)<\/(?:[a-z0-9_-]+:)?href>/i);
    if (!hrefMatch) continue;
    const href = hrefMatch[1].trim();

    const isCollection = /<(?:[a-z0-9_-]+:)?collection\b[^>]*\/?>/i.test(block);
    const sizeMatch = block.match(
      /<(?:[a-z0-9_-]+:)?getcontentlength\b[^>]*>(\d+)<\/(?:[a-z0-9_-]+:)?getcontentlength>/i
    );
    const modMatch = block.match(
      /<(?:[a-z0-9_-]+:)?getlastmodified\b[^>]*>([\s\S]*?)<\/(?:[a-z0-9_-]+:)?getlastmodified>/i
    );

    const decodedHref = (() => {
      try {
        return decodeURIComponent(href);
      } catch {
        return href;
      }
    })();
    const parts = decodedHref.replace(/\/+$/, '').split('/').filter(Boolean);
    const name = parts[parts.length - 1] || '/';

    items.push({
      href,
      name,
      sizeBytes: sizeMatch ? Number.parseInt(sizeMatch[1], 10) || 0 : 0,
      lastModified: modMatch ? modMatch[1].trim() : '',
      isCollection,
    });
  }

  return items;
}

const ROOM_ALPHABET = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';

export function generateSyncRoomCode(): string {
  let code = '';
  for (let i = 0; i < 6; i++) {
    code += ROOM_ALPHABET[Math.floor(Math.random() * ROOM_ALPHABET.length)];
  }
  return `${code.slice(0, 3)}-${code.slice(3)}`;
}

export function normalizeSyncRoomCode(raw: string): string {
  const clean = (raw || '').toUpperCase().replace(/[^A-Z0-9]/g, '').slice(0, 6);
  if (clean.length < 4) return '';
  return clean.length > 3 ? `${clean.slice(0, 3)}-${clean.slice(3)}` : clean;
}

export function buildQrSyncUrl(origin: string, roomCode: string): string {
  const cleanOrigin = (origin || '').replace(/\/+$/, '');
  const normalized = normalizeSyncRoomCode(roomCode);
  return `${cleanOrigin}/?syncRoom=${encodeURIComponent(normalized)}`;
}

export function extractSyncRoomFromSearch(search: string): string | null {
  try {
    const params = new URLSearchParams(search || '');
    const raw = params.get('syncRoom');
    if (!raw) return null;
    const norm = normalizeSyncRoomCode(raw);
    return norm.length >= 4 ? norm : null;
  } catch {
    return null;
  }
}
