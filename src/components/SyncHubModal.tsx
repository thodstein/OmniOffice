import { useEffect, useRef, useState } from 'react';
import QRCode from 'qrcode';
import {
  QrCode,
  Cloud,
  Copy,
  Check,
  RefreshCw,
  Upload,
  Download,
  Smartphone,
  Send,
  Folder,
  FileText,
  X,
  Loader2,
  AlertTriangle,
} from 'lucide-react';
import {
  WEBDAV_PRESETS,
  buildQrSyncUrl,
  generateSyncRoomCode,
  normalizeSyncRoomCode,
  parseWebDavPropfindXml,
  validateWebDavUrl,
  type WebDavFileItem,
} from '../utils/syncProtocols';

export interface WorkspaceSyncPayload {
  version: string;
  exportedAt: string;
  word: { title: string; html: string };
  excel: { title: string; sheets: unknown[] };
  slides: { title: string; slides: unknown[] };
}

interface SyncHubModalProps {
  isOpen: boolean;
  initialRoomCode?: string | null;
  onClose: () => void;
  getWorkspaceSnapshot: () => WorkspaceSyncPayload;
  onApplyWorkspaceSnapshot: (payload: WorkspaceSyncPayload, sourceLabel: string) => void;
  onToast?: (msg: string) => void;
}

export function SyncHubModal({
  isOpen,
  initialRoomCode,
  onClose,
  getWorkspaceSnapshot,
  onApplyWorkspaceSnapshot,
  onToast,
}: SyncHubModalProps) {
  const [activeTab, setActiveTab] = useState<'qr' | 'webdav'>('qr');

  // QR / LAN P2P state
  const [roomCode, setRoomCode] = useState<string>(() =>
    initialRoomCode ? normalizeSyncRoomCode(initialRoomCode) || generateSyncRoomCode() : generateSyncRoomCode()
  );
  const [joinInput, setJoinInput] = useState<string>('');
  const [qrDataUrl, setQrDataUrl] = useState<string>('');
  const [copiedLink, setCopiedLink] = useState<boolean>(false);
  const [wsConnected, setWsConnected] = useState<boolean>(false);
  const [peers, setPeers] = useState<Array<{ clientId: string; label: string }>>([]);
  const [syncLog, setSyncLog] = useState<string>('');
  const wsRef = useRef<WebSocket | null>(null);
  const clientIdRef = useRef<string>(`omni-${Math.random().toString(36).slice(2, 8)}`);

  // WebDAV state
  const [davUrl, setDavUrl] = useState<string>(WEBDAV_PRESETS[0].defaultUrl);
  const [davUser, setDavUser] = useState<string>('');
  const [davPass, setDavPass] = useState<string>('');
  const [davFiles, setDavFiles] = useState<WebDavFileItem[]>([]);
  const [davLoading, setDavLoading] = useState<boolean>(false);
  const [davError, setDavError] = useState<string | null>(null);
  const [davStatus, setDavStatus] = useState<string | null>(null);

  useEffect(() => {
    if (initialRoomCode) {
      const norm = normalizeSyncRoomCode(initialRoomCode);
      if (norm) setRoomCode(norm);
    }
  }, [initialRoomCode]);

  useEffect(() => {
    if (!isOpen) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [isOpen, onClose]);

  const shareUrl =
    typeof window !== 'undefined' ? buildQrSyncUrl(window.location.origin, roomCode) : '';

  useEffect(() => {
    if (!isOpen || !shareUrl) return;
    QRCode.toDataURL(shareUrl, {
      width: 220,
      margin: 2,
      color: { dark: '#0F172A', light: '#FFFFFF' },
    })
      .then(setQrDataUrl)
      .catch(() => setQrDataUrl(''));
  }, [isOpen, shareUrl]);

  // Live WebSocket room pairing on /lan-sync
  useEffect(() => {
    if (!isOpen || activeTab !== 'qr') return;
    const proto = window.location.protocol === 'https:' ? 'wss:' : 'ws:';
    const wsUrl = `${proto}//${window.location.host}/lan-sync`;
    const ws = new WebSocket(wsUrl);
    wsRef.current = ws;

    const ua = navigator.userAgent || '';
    const deviceLabel = /Android/i.test(ua)
      ? 'Android OmniOffice'
      : /Windows/i.test(ua)
        ? 'Windows OmniOffice'
        : 'Веб-станция OmniOffice';

    ws.onopen = () => {
      setWsConnected(true);
      ws.send(
        JSON.stringify({
          type: 'join',
          room: roomCode,
          clientId: clientIdRef.current,
          label: deviceLabel,
        })
      );
    };

    ws.onmessage = (ev) => {
      try {
        const msg = JSON.parse(String(ev.data)) as {
          type?: string;
          peers?: Array<{ clientId: string; label: string }>;
          senderLabel?: string;
          payloadJson?: string;
        };
        if (msg.type === 'presence' && Array.isArray(msg.peers)) {
          setPeers(msg.peers);
        } else if (msg.type === 'workspace-sync' && msg.payloadJson) {
          const snapshot = JSON.parse(msg.payloadJson) as WorkspaceSyncPayload;
          onApplyWorkspaceSnapshot(snapshot, msg.senderLabel || 'Связанное устройство');
          setSyncLog(
            `Получен пакет от «${msg.senderLabel || 'Устройство'}» в ${new Date().toLocaleTimeString('ru-RU')}`
          );
        }
      } catch {
        // ignore malformed packets
      }
    };

    ws.onclose = () => {
      setWsConnected(false);
    };

    return () => {
      ws.close();
      wsRef.current = null;
    };
  }, [isOpen, activeTab, roomCode, onApplyWorkspaceSnapshot]);

  if (!isOpen) return null;

  const handleCopyLink = () => {
    if (!shareUrl) return;
    navigator.clipboard?.writeText(shareUrl).catch(() => {});
    setCopiedLink(true);
    window.setTimeout(() => setCopiedLink(false), 1800);
  };

  const handleJoinRoom = () => {
    const norm = normalizeSyncRoomCode(joinInput);
    if (!norm) {
      setSyncLog('Введите корректный 6-значный код комнаты (например, K4M-92P).');
      return;
    }
    setRoomCode(norm);
    setJoinInput('');
    setSyncLog(`Подключено к комнате синхронизации ${norm}.`);
  };

  const handlePushToPeers = () => {
    const ws = wsRef.current;
    if (!ws || ws.readyState !== WebSocket.OPEN) {
      setSyncLog('Канал синхронизации ещё подключается — попробуйте через секунду.');
      return;
    }
    const snapshot = getWorkspaceSnapshot();
    ws.send(
      JSON.stringify({
        type: 'workspace-sync',
        room: roomCode,
        clientId: clientIdRef.current,
        senderLabel: /Android/i.test(navigator.userAgent) ? 'Android' : 'Windows / Desktop',
        payloadJson: JSON.stringify(snapshot),
      })
    );
    const time = new Date().toLocaleTimeString('ru-RU');
    setSyncLog(`Пакет Word + Excel + PowerPoint отправлен в комнату ${roomCode} (${time}).`);
    onToast?.(`Документы отправлены на связанные устройства (комната ${roomCode}).`);
  };

  // WebDAV Actions
  const handleWebDavList = async () => {
    const check = validateWebDavUrl(davUrl);
    if (!check.ok) {
      setDavError(check.error);
      return;
    }
    setDavLoading(true);
    setDavError(null);
    setDavStatus(null);
    try {
      const resp = await fetch('/api/webdav-proxy', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          url: check.url,
          method: 'PROPFIND',
          username: davUser,
          password: davPass,
        }),
      });
      const data = (await resp.json()) as {
        ok?: boolean;
        status?: number;
        statusText?: string;
        text?: string;
        error?: string;
      };
      if (!resp.ok || !data.ok) {
        setDavError(
          data.error ||
            `Сервер WebDAV вернул ${data.status || resp.status} ${data.statusText || ''}. Проверьте адрес и пароль приложения.`
        );
        return;
      }
      const parsed = parseWebDavPropfindXml(data.text || '');
      setDavFiles(parsed);
      setDavStatus(`Подключено к WebDAV · найдено объектов: ${parsed.length}`);
    } catch (err) {
      setDavError(err instanceof Error ? err.message : 'Ошибка запроса WebDAV.');
    } finally {
      setDavLoading(false);
    }
  };

  const handleWebDavUploadSnapshot = async () => {
    const check = validateWebDavUrl(davUrl);
    if (!check.ok) {
      setDavError(check.error);
      return;
    }
    setDavLoading(true);
    setDavError(null);
    setDavStatus(null);
    try {
      const base = check.url.endsWith('/') ? check.url : `${check.url}/`;
      const targetUrl = `${base}OmniOffice_Workspace.omnioffice.json`;
      const jsonStr = JSON.stringify(getWorkspaceSnapshot(), null, 2);
      const bytes = new TextEncoder().encode(jsonStr);
      let bin = '';
      for (let i = 0; i < bytes.length; i++) bin += String.fromCharCode(bytes[i]);
      const bodyBase64 = btoa(bin);

      const resp = await fetch('/api/webdav-proxy', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          url: targetUrl,
          method: 'PUT',
          username: davUser,
          password: davPass,
          bodyBase64,
          contentType: 'application/json; charset=utf-8',
        }),
      });
      const data = (await resp.json()) as { ok?: boolean; status?: number; error?: string };
      if (!resp.ok || !data.ok) {
        setDavError(data.error || `Не удалось загрузить файл (HTTP ${data.status || resp.status}).`);
        return;
      }
      setDavStatus('Снимок пакета (OmniOffice_Workspace.omnioffice.json) сохранён на WebDAV.');
      onToast?.('Пакет OmniOffice успешно выгружен на WebDAV.');
    } catch (err) {
      setDavError(err instanceof Error ? err.message : 'Ошибка выгрузки на WebDAV.');
    } finally {
      setDavLoading(false);
    }
  };

  const handleWebDavDownloadFile = async (file: WebDavFileItem) => {
    const check = validateWebDavUrl(davUrl);
    if (!check.ok) return;
    setDavLoading(true);
    setDavError(null);
    try {
      const origin = new URL(check.url).origin;
      const targetUrl = file.href.startsWith('http') ? file.href : `${origin}${file.href}`;
      const resp = await fetch('/api/webdav-proxy', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          url: targetUrl,
          method: 'GET',
          username: davUser,
          password: davPass,
        }),
      });
      const data = (await resp.json()) as { ok?: boolean; bodyBase64?: string; error?: string };
      if (!resp.ok || !data.ok || !data.bodyBase64) {
        setDavError(data.error || 'Не удалось скачать файл с WebDAV.');
        return;
      }
      const rawBin = atob(data.bodyBase64);
      const bytes = new Uint8Array(rawBin.length);
      for (let i = 0; i < rawBin.length; i++) bytes[i] = rawBin.charCodeAt(i);
      const text = new TextDecoder().decode(bytes);
      const parsed = JSON.parse(text) as WorkspaceSyncPayload;
      if (parsed.word && parsed.excel && parsed.slides) {
        onApplyWorkspaceSnapshot(parsed, `WebDAV (${file.name})`);
        setDavStatus(`Пакет «${file.name}» восстановлен из WebDAV.`);
      } else {
        setDavError('Выбранный файл не является снимком рабочего пространства .omnioffice.json.');
      }
    } catch {
      setDavError('Не удалось разобрать скачанный файл WebDAV.');
    } finally {
      setDavLoading(false);
    }
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-[#0F172A]/60 backdrop-blur-[2px] p-3 sm:p-5"
      role="dialog"
      aria-modal="true"
      aria-label="Синхронизация Windows и Android без Google (QR и WebDAV)"
      onClick={onClose}
    >
      <div
        className="flex max-h-[90vh] w-full max-w-3xl flex-col overflow-hidden rounded-xl border border-[#D8DDE6] bg-white shadow-2xl dark:border-[#334155] dark:bg-[#0F172A]"
        onClick={(e) => e.stopPropagation()}
      >
        {/* Header */}
        <div className="flex items-center justify-between gap-3 border-b border-[#E2E8F0] bg-[#F8FAFC] px-5 py-3.5 dark:border-[#1E293B] dark:bg-[#1E293B]">
          <div className="flex items-center gap-2.5">
            <div className="flex h-8 w-8 items-center justify-center rounded-lg bg-[#107C41] text-white">
              <QrCode className="h-4 w-4" aria-hidden="true" />
            </div>
            <div>
              <h2 className="text-sm font-bold text-[#0F172A] dark:text-[#F8FAFC]">
                Автономная синхронизация Windows ↔ Android
              </h2>
              <p className="text-[11px] text-[#64748B] dark:text-[#94A3B8]">
                Обмен документами без Google-сервисов: QR-комната Wi-Fi/P2P и протокол WebDAV
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Закрыть окно синхронизации"
            className="rounded-md p-1.5 text-[#64748B] hover:bg-[#E2E8F0] dark:text-[#94A3B8] dark:hover:bg-[#334155]"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        {/* Mode Tabs */}
        <div className="flex border-b border-[#E2E8F0] bg-white px-5 pt-2 dark:border-[#1E293B] dark:bg-[#0F172A]">
          <button
            type="button"
            onClick={() => setActiveTab('qr')}
            className={`inline-flex items-center gap-1.5 border-b-2 px-3 py-2 text-xs font-semibold transition-colors ${
              activeTab === 'qr'
                ? 'border-[#107C41] text-[#107C41] dark:border-[#34D399] dark:text-[#34D399]'
                : 'border-transparent text-[#64748B] hover:text-[#1E2430] dark:text-[#94A3B8] dark:hover:text-[#F8FAFC]'
            }`}
          >
            <Smartphone className="h-3.5 w-3.5" aria-hidden="true" />
            <span>QR-код Wi-Fi / P2P</span>
          </button>
          <button
            type="button"
            onClick={() => setActiveTab('webdav')}
            className={`inline-flex items-center gap-1.5 border-b-2 px-3 py-2 text-xs font-semibold transition-colors ${
              activeTab === 'webdav'
                ? 'border-[#185ABD] text-[#185ABD] dark:border-[#60A5FA] dark:text-[#60A5FA]'
                : 'border-transparent text-[#64748B] hover:text-[#1E2430] dark:text-[#94A3B8] dark:hover:text-[#F8FAFC]'
            }`}
          >
            <Cloud className="h-3.5 w-3.5" aria-hidden="true" />
            <span>WebDAV (Nextcloud / Яндекс.Диск / NAS)</span>
          </button>
        </div>

        {/* Tab Body */}
        <div className="flex-1 overflow-y-auto p-5">
          {activeTab === 'qr' ? (
            <div className="grid grid-cols-1 md:grid-cols-2 gap-5">
              <div className="flex flex-col items-center justify-center rounded-xl border border-[#E2E8F0] bg-[#F8FAFC] p-5 text-center dark:border-[#334155] dark:bg-[#1E293B]">
                {qrDataUrl ? (
                  <img
                    src={qrDataUrl}
                    alt={`QR-код комнаты ${roomCode}`}
                    className="h-48 w-48 rounded-lg border border-[#E2E8F0] bg-white p-2 shadow-xs"
                  />
                ) : (
                  <div className="flex h-48 w-48 items-center justify-center rounded-lg border border-[#CBD5E1] bg-white text-xs text-[#64748B]">
                    Генерация QR…
                  </div>
                )}
                <div className="mt-3 text-xs text-[#64748B] dark:text-[#94A3B8]">
                  Код комнаты синхронизации
                </div>
                <div className="mt-1 font-mono text-xl font-bold tracking-widest text-[#0F172A] dark:text-[#F8FAFC]">
                  {roomCode}
                </div>
                <div className="mt-3 flex items-center gap-2">
                  <button
                    type="button"
                    onClick={handleCopyLink}
                    className="inline-flex items-center gap-1.5 rounded-md border border-[#CBD5E1] bg-white px-3 py-1.5 text-xs font-medium text-[#1E2430] hover:bg-[#F1F5F9] dark:border-[#475569] dark:bg-[#0F172A] dark:text-[#E2E8F0]"
                  >
                    {copiedLink ? <Check className="h-3.5 w-3.5 text-[#107C41]" /> : <Copy className="h-3.5 w-3.5" />}
                    <span>{copiedLink ? 'Ссылка скопирована' : 'Копировать ссылку'}</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => setRoomCode(generateSyncRoomCode())}
                    className="inline-flex items-center gap-1 rounded-md border border-[#CBD5E1] bg-white px-2.5 py-1.5 text-xs font-medium text-[#475569] hover:bg-[#F1F5F9] dark:border-[#475569] dark:bg-[#0F172A] dark:text-[#CBD5E1]"
                    title="Создать новый код комнаты"
                  >
                    <RefreshCw className="h-3.5 w-3.5" />
                  </button>
                </div>
              </div>

              <div className="flex flex-col justify-between space-y-4">
                <div className="space-y-3">
                  <div className="rounded-lg border border-[#E2E8F0] bg-[#F8FAFC] p-3.5 dark:border-[#334155] dark:bg-[#1E293B]">
                    <div className="flex items-center justify-between text-xs font-semibold text-[#0F172A] dark:text-[#F8FAFC]">
                      <span>Активные устройства в комнате</span>
                      <span className="font-mono tabular-nums text-[#107C41] dark:text-[#34D399]">
                        {wsConnected ? peers.length : 0}
                      </span>
                    </div>
                    <p className="mt-1 text-[11px] text-[#64748B] dark:text-[#94A3B8]">
                      Отсканируйте QR-код с телефона Android или введите код комнаты на втором ПК.
                    </p>
                    {peers.length > 0 && (
                      <ul className="mt-2 space-y-1 text-xs text-[#334155] dark:text-[#CBD5E1]">
                        {peers.map((p) => (
                          <li key={p.clientId} className="flex items-center justify-between">
                            <span>{p.label}</span>
                            <span className="font-mono text-[10px] text-[#94A3B8]">
                              {p.clientId === clientIdRef.current ? 'это устройство' : p.clientId}
                            </span>
                          </li>
                        ))}
                      </ul>
                    )}
                  </div>

                  <div>
                    <label className="block text-[11px] font-semibold text-[#475569] dark:text-[#94A3B8] mb-1">
                      Подключиться к другому устройству по коду
                    </label>
                    <div className="flex gap-2">
                      <input
                        type="text"
                        value={joinInput}
                        onChange={(e) => setJoinInput(e.target.value.toUpperCase())}
                        placeholder="Например: K4M-92P"
                        className="flex-1 rounded-md border border-[#CBD5E1] bg-white px-3 py-1.5 font-mono text-xs uppercase text-[#0F172A] focus:border-[#107C41] focus:outline-none dark:border-[#334155] dark:bg-[#1E293B] dark:text-[#F8FAFC]"
                      />
                      <button
                        type="button"
                        onClick={handleJoinRoom}
                        className="rounded-md border border-[#CBD5E1] bg-white px-3 py-1.5 text-xs font-semibold text-[#1E2430] hover:bg-[#F1F5F9] dark:border-[#334155] dark:bg-[#1E293B] dark:text-[#E2E8F0]"
                      >
                        Войти
                      </button>
                    </div>
                  </div>
                </div>

                <div className="space-y-2">
                  <button
                    type="button"
                    onClick={handlePushToPeers}
                    className="inline-flex w-full items-center justify-center gap-2 rounded-lg bg-[#107C41] px-4 py-2.5 text-xs font-semibold text-white hover:bg-[#0D6635]"
                  >
                    <Send className="h-3.5 w-3.5" aria-hidden="true" />
                    <span>Отправить Word + Excel + PowerPoint в комнату</span>
                  </button>
                  {syncLog && (
                    <p className="text-[11px] text-[#475569] dark:text-[#94A3B8]">{syncLog}</p>
                  )}
                </div>
              </div>
            </div>
          ) : (
            <div className="space-y-4">
              {/* Presets */}
              <div className="flex flex-wrap gap-2">
                {WEBDAV_PRESETS.map((p) => (
                  <button
                    key={p.id}
                    type="button"
                    onClick={() => {
                      setDavUrl(p.defaultUrl);
                      setDavError(null);
                    }}
                    className="rounded-md border border-[#CBD5E1] bg-[#F8FAFC] px-2.5 py-1.5 text-xs font-medium text-[#1E2430] hover:border-[#185ABD] hover:bg-[#EFF6FF] dark:border-[#334155] dark:bg-[#1E293B] dark:text-[#E2E8F0]"
                  >
                    {p.label}
                  </button>
                ))}
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
                <div className="sm:col-span-3">
                  <label className="block text-[11px] font-semibold text-[#475569] dark:text-[#94A3B8] mb-1">
                    Адрес папки WebDAV (URL)
                  </label>
                  <input
                    type="url"
                    value={davUrl}
                    onChange={(e) => setDavUrl(e.target.value)}
                    placeholder="https://webdav.yandex.ru/OmniOffice/"
                    className="w-full rounded-md border border-[#CBD5E1] bg-white px-3 py-2 text-xs text-[#0F172A] focus:border-[#185ABD] focus:outline-none dark:border-[#334155] dark:bg-[#1E293B] dark:text-[#F8FAFC]"
                  />
                </div>
                <div>
                  <label className="block text-[11px] font-semibold text-[#475569] dark:text-[#94A3B8] mb-1">
                    Логин
                  </label>
                  <input
                    type="text"
                    value={davUser}
                    onChange={(e) => setDavUser(e.target.value)}
                    placeholder="user@domain.ru"
                    className="w-full rounded-md border border-[#CBD5E1] bg-white px-3 py-2 text-xs text-[#0F172A] focus:border-[#185ABD] focus:outline-none dark:border-[#334155] dark:bg-[#1E293B] dark:text-[#F8FAFC]"
                  />
                </div>
                <div className="sm:col-span-2">
                  <label className="block text-[11px] font-semibold text-[#475569] dark:text-[#94A3B8] mb-1">
                    Пароль приложения (не сохраняется на сервере)
                  </label>
                  <input
                    type="password"
                    value={davPass}
                    onChange={(e) => setDavPass(e.target.value)}
                    placeholder="••••••••••••"
                    className="w-full rounded-md border border-[#CBD5E1] bg-white px-3 py-2 text-xs text-[#0F172A] focus:border-[#185ABD] focus:outline-none dark:border-[#334155] dark:bg-[#1E293B] dark:text-[#F8FAFC]"
                  />
                </div>
              </div>

              <div className="flex flex-wrap gap-2">
                <button
                  type="button"
                  disabled={davLoading}
                  onClick={handleWebDavList}
                  className="inline-flex items-center gap-1.5 rounded-md border border-[#CBD5E1] bg-white px-3 py-2 text-xs font-semibold text-[#1E2430] hover:bg-[#F1F5F9] disabled:opacity-50 dark:border-[#334155] dark:bg-[#1E293B] dark:text-[#E2E8F0]"
                >
                  {davLoading ? <Loader2 className="h-3.5 w-3.5 animate-spin" /> : <RefreshCw className="h-3.5 w-3.5" />}
                  <span>Список файлов (PROPFIND)</span>
                </button>
                <button
                  type="button"
                  disabled={davLoading}
                  onClick={handleWebDavUploadSnapshot}
                  className="inline-flex items-center gap-1.5 rounded-md bg-[#185ABD] px-3.5 py-2 text-xs font-semibold text-white hover:bg-[#144A9C] disabled:opacity-50"
                >
                  <Upload className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Выгрузить пакет на WebDAV</span>
                </button>
              </div>

              {davError && (
                <div className="flex items-start gap-2 rounded-lg border border-[#FECACA] bg-[#FEF2F2] p-3 text-xs text-[#991B1B] dark:border-[#7F1D1D] dark:bg-[#450A0A]/40 dark:text-[#FCA5A5]">
                  <AlertTriangle className="h-4 w-4 shrink-0 mt-0.5" />
                  <span>{davError}</span>
                </div>
              )}

              {davStatus && (
                <div className="rounded-lg border border-[#BBF7D0] bg-[#F0FDF4] px-3 py-2 text-xs font-medium text-[#166534] dark:border-[#14532D] dark:bg-[#052E16]/40 dark:text-[#86EFAC]">
                  {davStatus}
                </div>
              )}

              {davFiles.length > 0 && (
                <div className="rounded-lg border border-[#E2E8F0] divide-y divide-[#E2E8F0] dark:border-[#334155] dark:divide-[#1E293B]">
                  {davFiles.map((item) => (
                    <div
                      key={item.href}
                      className="flex items-center justify-between gap-2 px-3 py-2 text-xs"
                    >
                      <div className="flex items-center gap-2 min-w-0">
                        {item.isCollection ? (
                          <Folder className="h-3.5 w-3.5 shrink-0 text-[#D97706]" />
                        ) : (
                          <FileText className="h-3.5 w-3.5 shrink-0 text-[#185ABD]" />
                        )}
                        <span className="truncate font-medium text-[#1E2430] dark:text-[#E2E8F0]">
                          {item.name}
                        </span>
                      </div>
                      <div className="flex items-center gap-2 shrink-0">
                        {!item.isCollection && (
                          <span className="font-mono text-[11px] text-[#64748B] tabular-nums">
                            {Math.max(1, Math.round(item.sizeBytes / 1024))} КБ
                          </span>
                        )}
                        {!item.isCollection && item.name.endsWith('.json') && (
                          <button
                            type="button"
                            onClick={() => handleWebDavDownloadFile(item)}
                            className="inline-flex items-center gap-1 rounded border border-[#CBD5E1] px-2 py-1 text-[11px] font-semibold text-[#185ABD] hover:bg-[#EFF6FF] dark:border-[#334155] dark:text-[#60A5FA]"
                          >
                            <Download className="h-3 w-3" />
                            <span>Открыть</span>
                          </button>
                        )}
                      </div>
                    </div>
                  ))}
                </div>
              )}
            </div>
          )}
        </div>
      </div>
    </div>
  );
}
