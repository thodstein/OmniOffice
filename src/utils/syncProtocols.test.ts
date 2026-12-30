import test from 'node:test';
import assert from 'node:assert/strict';
import {
  validateWebDavUrl,
  parseWebDavPropfindXml,
  buildBasicAuthHeader,
  generateSyncRoomCode,
  normalizeSyncRoomCode,
  buildQrSyncUrl,
  extractSyncRoomFromSearch,
} from './syncProtocols';

test('syncProtocols: validateWebDavUrl accepts valid HTTPS/LAN URLs and blocks metadata SSRF', () => {
  assert.equal(validateWebDavUrl('https://webdav.yandex.ru/OmniOffice/').ok, true);
  assert.equal(validateWebDavUrl('http://192.168.1.50:5005/dav').ok, true);
  assert.equal(validateWebDavUrl('http://169.254.169.254/latest/meta-data/').ok, false);
  assert.equal(validateWebDavUrl('ftp://example.com/files').ok, false);
});

test('syncProtocols: parseWebDavPropfindXml parses Nextcloud and Yandex multistatus XML', () => {
  const xml = `<?xml version="1.0" encoding="utf-8"?>
  <d:multistatus xmlns:d="DAV:">
    <d:response>
      <d:href>/OmniOffice/</d:href>
      <d:propstat><d:prop><d:resourcetype><d:collection/></d:resourcetype></d:prop></d:propstat>
    </d:response>
    <d:response>
      <d:href>/OmniOffice/%D0%9E%D1%82%D1%87%D0%B5%D1%82.docx</d:href>
      <d:propstat><d:prop>
        <d:getcontentlength>42810</d:getcontentlength>
        <d:getlastmodified>Wed, 30 Dec 2026 09:00:00 GMT</d:getlastmodified>
      </d:prop></d:propstat>
    </d:response>
  </d:multistatus>`;

  const items = parseWebDavPropfindXml(xml);
  assert.equal(items.length, 2);
  assert.equal(items[0].isCollection, true);
  assert.equal(items[1].name, 'Отчет.docx');
  assert.equal(items[1].sizeBytes, 42810);
});

test('syncProtocols: Basic auth and QR sync room URLs round-trip cleanly', () => {
  assert.ok(buildBasicAuthHeader('user', 'pass').startsWith('Basic '));
  const code = generateSyncRoomCode();
  assert.match(code, /^[A-Z2-9]{3}-[A-Z2-9]{3}$/);
  assert.equal(normalizeSyncRoomCode('abc 789'), 'ABC-789');

  const url = buildQrSyncUrl('https://omnioffice.local/', code);
  const parsed = new URL(url);
  assert.equal(extractSyncRoomFromSearch(parsed.search), code);
});
