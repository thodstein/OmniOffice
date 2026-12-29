import JSZip from 'jszip';
import type { DriveFileItem, DriveRevisionItem, LoadedDriveContextFile } from '../types/office';

const DRIVE_API_BASE = 'https://www.googleapis.com/drive/v3';
const DRIVE_UPLOAD_BASE = 'https://www.googleapis.com/upload/drive/v3';

export class DriveAuthError extends Error {
  constructor(message = 'Сессия Google Диска истекла. Войдите снова.') {
    super(message);
    this.name = 'DriveAuthError';
  }
}

async function driveFetch(url: string, accessToken: string, init?: RequestInit): Promise<Response> {
  const response = await fetch(url, {
    ...init,
    headers: {
      Authorization: `Bearer ${accessToken}`,
      ...(init?.headers || {}),
    },
  });

  if (response.status === 401) {
    throw new DriveAuthError('Токен Google Диска недействителен или истёк (401). Пожалуйста, войдите повторно.');
  }

  if (!response.ok) {
    let detail = `Ошибка Google Drive API (${response.status})`;
    try {
      const errJson = await response.json();
      if (errJson?.error?.message) {
        detail = errJson.error.message;
      }
    } catch {
      // keep default message
    }
    throw new Error(detail);
  }

  return response;
}

export function buildDriveQuery(options: {
  searchQuery?: string;
  folderId?: string | null;
  onlyOmniCoreHint?: boolean;
}): string {
  const clauses: string[] = ['trashed = false'];

  if (options.folderId) {
    const safeFolder = options.folderId.replace(/'/g, "\\'");
    clauses.push(`'${safeFolder}' in parents`);
  }

  if (options.onlyOmniCoreHint) {
    clauses.push(
      "(name contains 'омникор' or name contains 'Омникор' or name contains 'omnicore' or name contains 'OmniCore' or name contains 'ТЗ' or name contains 'тз')"
    );
  } else if (options.searchQuery && options.searchQuery.trim().length > 0) {
    const escaped = options.searchQuery.trim().replace(/'/g, "\\'");
    clauses.push(`name contains '${escaped}'`);
  }

  return clauses.join(' and ');
}

export async function listDriveFiles(
  accessToken: string,
  options: {
    searchQuery?: string;
    folderId?: string | null;
    onlyOmniCoreHint?: boolean;
    pageSize?: number;
  } = {}
): Promise<DriveFileItem[]> {
  const q = buildDriveQuery(options);
  const params = new URLSearchParams({
    q,
    pageSize: String(options.pageSize ?? 50),
    orderBy: 'folder,modifiedTime desc',
    fields:
      'files(id,name,mimeType,modifiedTime,size,parents,webViewLink,owners(displayName,emailAddress))',
  });

  const res = await driveFetch(`${DRIVE_API_BASE}/files?${params.toString()}`, accessToken);
  const data = (await res.json()) as { files?: DriveFileItem[] };
  return data.files ?? [];
}

export async function extractDocxText(buffer: ArrayBuffer): Promise<string> {
  const zip = await JSZip.loadAsync(buffer);
  const documentXml = zip.file('word/document.xml');
  if (!documentXml) {
    return '[Файл DOCX не содержит word/document.xml]';
  }
  const xmlText = await documentXml.async('string');
  const withBreaks = xmlText
    .replace(/<\/w:p>/g, '\n')
    .replace(/<w:tab\/>/g, '\t')
    .replace(/<w:br\s*\/?>/g, '\n')
    .replace(/<[^>]+>/g, '');

  return withBreaks
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

export async function readDriveFileContent(
  accessToken: string,
  file: DriveFileItem
): Promise<LoadedDriveContextFile> {
  const maxChars = 30000;
  let content = '';

  if (file.mimeType === 'application/vnd.google-apps.document') {
    const res = await driveFetch(
      `${DRIVE_API_BASE}/files/${encodeURIComponent(file.id)}/export?mimeType=text/plain`,
      accessToken
    );
    content = await res.text();
  } else if (file.mimeType === 'application/vnd.google-apps.spreadsheet') {
    const res = await driveFetch(
      `${DRIVE_API_BASE}/files/${encodeURIComponent(file.id)}/export?mimeType=text/csv`,
      accessToken
    );
    content = await res.text();
  } else if (file.mimeType === 'application/vnd.google-apps.presentation') {
    const res = await driveFetch(
      `${DRIVE_API_BASE}/files/${encodeURIComponent(file.id)}/export?mimeType=text/plain`,
      accessToken
    );
    content = await res.text();
  } else if (
    file.mimeType ===
      'application/vnd.openxmlformats-officedocument.wordprocessingml.document' ||
    file.name.toLowerCase().endsWith('.docx')
  ) {
    const res = await driveFetch(
      `${DRIVE_API_BASE}/files/${encodeURIComponent(file.id)}?alt=media`,
      accessToken
    );
    const buffer = await res.arrayBuffer();
    content = await extractDocxText(buffer);
  } else if (
    file.mimeType.startsWith('text/') ||
    file.mimeType === 'application/json' ||
    file.mimeType === 'application/xml' ||
    /\.(md|txt|json|yaml|yml|ts|tsx|js|py|html|css|csv|xml|sql)$/i.test(file.name)
  ) {
    const res = await driveFetch(
      `${DRIVE_API_BASE}/files/${encodeURIComponent(file.id)}?alt=media`,
      accessToken
    );
    content = await res.text();
  } else {
    content = `[Бинарный файл «${file.name}» (${file.mimeType}). Для анализа рекомендуется текстовый документ, Google Документ, DOCX или Markdown.]`;
  }

  const truncated = content.length > maxChars;
  return {
    id: file.id,
    name: file.name,
    mimeType: file.mimeType,
    modifiedTime: file.modifiedTime,
    content: truncated ? content.slice(0, maxChars) : content,
    truncated,
  };
}

export async function downloadDriveFileBuffer(
  accessToken: string,
  fileId: string,
  exportMimeType?: string
): Promise<ArrayBuffer> {
  const url = exportMimeType
    ? `${DRIVE_API_BASE}/files/${encodeURIComponent(fileId)}/export?mimeType=${encodeURIComponent(exportMimeType)}`
    : `${DRIVE_API_BASE}/files/${encodeURIComponent(fileId)}?alt=media`;
  const res = await driveFetch(url, accessToken);
  return res.arrayBuffer();
}

export async function listFileRevisions(
  accessToken: string,
  fileId: string
): Promise<DriveRevisionItem[]> {
  const params = new URLSearchParams({
    fields:
      'revisions(id,modifiedTime,size,keepForever,originalFilename,lastModifyingUser(displayName,emailAddress))',
  });
  const res = await driveFetch(
    `${DRIVE_API_BASE}/files/${encodeURIComponent(fileId)}/revisions?${params.toString()}`,
    accessToken
  );
  const data = (await res.json()) as { revisions?: DriveRevisionItem[] };
  return (data.revisions ?? []).reverse();
}

export async function createDriveDocument(
  accessToken: string,
  options: {
    name: string;
    content: string;
    mimeType?: string;
    convertToGoogleDoc?: boolean;
    parentFolderId?: string | null;
  }
): Promise<DriveFileItem> {
  const metadata: Record<string, unknown> = {
    name: options.name,
    mimeType: options.convertToGoogleDoc
      ? 'application/vnd.google-apps.document'
      : options.mimeType || 'text/markdown',
  };
  if (options.parentFolderId) {
    metadata.parents = [options.parentFolderId];
  }

  const boundary = 'omnioffice_tz_boundary_928374';
  const uploadMime = options.convertToGoogleDoc
    ? 'text/html'
    : options.mimeType || 'text/markdown';

  const body =
    `--${boundary}\r\n` +
    `Content-Type: application/json; charset=UTF-8\r\n\r\n` +
    `${JSON.stringify(metadata)}\r\n` +
    `--${boundary}\r\n` +
    `Content-Type: ${uploadMime}; charset=UTF-8\r\n\r\n` +
    `${options.content}\r\n` +
    `--${boundary}--`;

  const res = await driveFetch(
    `${DRIVE_UPLOAD_BASE}/files?uploadType=multipart&fields=id,name,mimeType,modifiedTime,webViewLink`,
    accessToken,
    {
      method: 'POST',
      headers: {
        'Content-Type': `multipart/related; boundary=${boundary}`,
      },
      body,
    }
  );

  return (await res.json()) as DriveFileItem;
}

export async function updateDriveFileContent(
  accessToken: string,
  fileId: string,
  content: string | Blob,
  contentType = 'text/markdown; charset=UTF-8'
): Promise<DriveFileItem> {
  const res = await driveFetch(
    `${DRIVE_UPLOAD_BASE}/files/${encodeURIComponent(fileId)}?uploadType=media&fields=id,name,mimeType,modifiedTime,webViewLink`,
    accessToken,
    {
      method: 'PATCH',
      headers: {
        'Content-Type': contentType,
      },
      body: content,
    }
  );
  return (await res.json()) as DriveFileItem;
}

export async function deleteDriveFile(accessToken: string, fileId: string): Promise<void> {
  await driveFetch(`${DRIVE_API_BASE}/files/${encodeURIComponent(fileId)}`, accessToken, {
    method: 'DELETE',
  });
}

export async function ensureOmniOfficeFolder(
  accessToken: string,
  folderName = 'OmniOffice'
): Promise<{ folder: DriveFileItem; created: boolean }> {
  const safeName = folderName.replace(/'/g, "\\'");
  const q = `mimeType = 'application/vnd.google-apps.folder' and name = '${safeName}' and trashed = false`;
  const params = new URLSearchParams({
    q,
    pageSize: '5',
    fields: 'files(id,name,mimeType,modifiedTime,webViewLink)',
  });

  const searchRes = await driveFetch(`${DRIVE_API_BASE}/files?${params.toString()}`, accessToken);
  const searchData = (await searchRes.json()) as { files?: DriveFileItem[] };

  if (searchData.files && searchData.files.length > 0) {
    return { folder: searchData.files[0], created: false };
  }

  const createRes = await driveFetch(
    `${DRIVE_API_BASE}/files?fields=id,name,mimeType,modifiedTime,webViewLink`,
    accessToken,
    {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        name: folderName,
        mimeType: 'application/vnd.google-apps.folder',
      }),
    }
  );

  const createdFolder = (await createRes.json()) as DriveFileItem;
  return { folder: createdFolder, created: true };
}

export interface OmniOfficeBundleFileSpec {
  name: string;
  content: string | Blob;
  uploadMimeType: string;
  targetMimeType: string;
}

export async function saveBundleToOmniOfficeFolder(
  accessToken: string,
  bundleFiles: OmniOfficeBundleFileSpec[],
  folderName = 'OmniOffice'
): Promise<{
  folder: DriveFileItem;
  folderCreated: boolean;
  savedFiles: Array<{ file: DriveFileItem; action: 'created' | 'updated' }>;
}> {
  const { folder, created: folderCreated } = await ensureOmniOfficeFolder(accessToken, folderName);

  // List existing files in OmniOffice folder so repeated saves create revisions instead of duplicates
  const existing = await listDriveFiles(accessToken, { folderId: folder.id, pageSize: 100 });
  const existingByName = new Map(existing.map((f) => [f.name, f]));

  const savedFiles: Array<{ file: DriveFileItem; action: 'created' | 'updated' }> = [];

  for (const spec of bundleFiles) {
    const match = existingByName.get(spec.name);
    const isBlob = spec.content instanceof Blob;
    const contentTypeHeader = isBlob
      ? spec.uploadMimeType
      : `${spec.uploadMimeType}; charset=UTF-8`;

    if (match) {
      const updated = await updateDriveFileContent(
        accessToken,
        match.id,
        spec.content,
        contentTypeHeader
      );
      savedFiles.push({ file: updated, action: 'updated' });
    } else {
      const boundary = `omnioffice_bundle_${Math.random().toString(36).slice(2, 10)}`;
      const metadata = {
        name: spec.name,
        mimeType: spec.targetMimeType,
        parents: [folder.id],
      };

      const preamble =
        `--${boundary}\r\n` +
        `Content-Type: application/json; charset=UTF-8\r\n\r\n` +
        `${JSON.stringify(metadata)}\r\n` +
        `--${boundary}\r\n` +
        `Content-Type: ${contentTypeHeader}\r\n\r\n`;
      const epilogue = `\r\n--${boundary}--`;

      const body: BodyInit = isBlob
        ? new Blob([preamble, spec.content, epilogue])
        : `${preamble}${spec.content}${epilogue}`;

      const res = await driveFetch(
        `${DRIVE_UPLOAD_BASE}/files?uploadType=multipart&fields=id,name,mimeType,modifiedTime,webViewLink`,
        accessToken,
        {
          method: 'POST',
          headers: { 'Content-Type': `multipart/related; boundary=${boundary}` },
          body,
        }
      );
      const createdFile = (await res.json()) as DriveFileItem;
      savedFiles.push({ file: createdFile, action: 'created' });
    }
  }

  return { folder, folderCreated, savedFiles };
}

