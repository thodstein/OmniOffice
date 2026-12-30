import { useEffect, useRef, useState } from 'react';
import * as Y from 'yjs';
import { IndexeddbPersistence } from 'y-indexeddb';
import {
  CheckCircle2,
  Download,
  Lock,
  Network,
  QrCode,
  ShieldCheck,
  Unlock,
  Upload,
  Users,
  Wifi,
  WifiOff,
} from 'lucide-react';
import {
  decryptVaultPayload,
  encryptVaultPayload,
  parseVaultEnvelope,
  serializeVaultEnvelope,
} from '../utils/vaultCrypto';
import { generateQrCodeDataUrl } from '../utils/wordDiffDonor';

interface VaultAndLanSyncCardProps {
  onNotify: (msg: string) => void;
}

interface LanPresencePeer {
  clientId: string;
  label: string;
}

function uint8ToBase64(bytes: Uint8Array): string {
  let binary = '';
  for (let i = 0; i < bytes.length; i++) {
    binary += String.fromCharCode(bytes[i]);
  }
  return btoa(binary);
}

function base64ToUint8(b64: string): Uint8Array {
  const binary = atob(b64);
  const out = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    out[i] = binary.charCodeAt(i);
  }
  return out;
}

export function VaultAndLanSyncCard({ onNotify }: VaultAndLanSyncCardProps) {
  // === Encrypted Vault (AES-256-GCM) ===
  const [vaultPassword, setVaultPassword] = useState('');
  const [vaultNote, setVaultNote] = useState(
    'Конфиденциальная заметка OmniOffice v2.0: ключи, условия договора, внутренний бюджет.'
  );
  const [encryptedJson, setEncryptedJson] = useState('');
  const [decryptedPreview, setDecryptedPreview] = useState('');
  const [vaultBusy, setVaultBusy] = useState(false);
  const vaultFileInputRef = useRef<HTMLInputElement | null>(null);

  // === Real CRDT (Yjs + IndexedDB + WebSocket /lan-sync) ===
  const [roomCode, setRoomCode] = useState('omnioffice-local-1');
  const [peerLabel, setPeerLabel] = useState('Рабочая станция');
  const [wsStatus, setWsStatus] = useState<'disconnected' | 'connecting' | 'connected'>('disconnected');
  const [peers, setPeers] = useState<LanPresencePeer[]>([]);
  const [sharedText, setSharedText] = useState('');
  const [pendingOfflineDeltas, setPendingOfflineDeltas] = useState(0);
  const [qrUrl, setQrUrl] = useState('');
  const [showQr, setShowQr] = useState(false);

  const ydocRef = useRef<Y.Doc | null>(null);
  const ytextRef = useRef<Y.Text | null>(null);
  const wsRef = useRef<WebSocket | null>(null);
  const persistenceRef = useRef<IndexeddbPersistence | null>(null);
  const clientIdRef = useRef<string>(`peer-${Math.random().toString(36).slice(2, 8)}`);
  const isRemoteRef = useRef(false);

  const setupYDoc = (room: string) => {
    persistenceRef.current?.destroy();
    ydocRef.current?.destroy();

    const doc = new Y.Doc();
    const ytext = doc.getText('shared-note');
    ydocRef.current = doc;
    ytextRef.current = ytext;

    const persistence = new IndexeddbPersistence(`omnioffice-yjs-${room}`, doc);
    persistenceRef.current = persistence;

    persistence.on('synced', () => {
      if (ytext.length === 0) {
        ytext.insert(0, 'Общий офлайн-блок CRDT (Yjs). Любые правки объединяются без конфликтов.');
      }
      setSharedText(ytext.toString());
    });

    ytext.observe(() => {
      setSharedText(ytext.toString());
    });

    doc.on('update', (update: Uint8Array, origin: unknown) => {
      if (origin === 'remote') return;
      const ws = wsRef.current;
      if (ws && ws.readyState === WebSocket.OPEN) {
        ws.send(
          JSON.stringify({
            type: 'yjs-update',
            room,
            clientId: clientIdRef.current,
            updateB64: uint8ToBase64(update),
          })
        );
      } else {
        setPendingOfflineDeltas((c) => c + 1);
      }
    });
  };

  useEffect(() => {
    setupYDoc(roomCode);
    return () => {
      wsRef.current?.close();
      wsRef.current = null;
      persistenceRef.current?.destroy();
      ydocRef.current?.destroy();
    };
  }, [roomCode]);

  const disconnectLan = () => {
    wsRef.current?.close();
    wsRef.current = null;
    setWsStatus('disconnected');
    setPeers([]);
  };

  const connectLan = () => {
    const cleanRoom = roomCode.trim().replace(/[^a-zA-Z0-9_-]/g, '').slice(0, 48) || 'omnioffice-local-1';
    if (cleanRoom !== roomCode) setRoomCode(cleanRoom);
    disconnectLan();
    setWsStatus('connecting');

    const proto = window.location.protocol === 'https:' ? 'wss:' : 'ws:';
    const wsUrl = `${proto}//${window.location.host}/lan-sync`;
    const ws = new WebSocket(wsUrl);
    wsRef.current = ws;

    ws.onopen = () => {
      setWsStatus('connected');
      setPendingOfflineDeltas(0);
      ws.send(
        JSON.stringify({
          type: 'join',
          room: cleanRoom,
          clientId: clientIdRef.current,
          label: peerLabel.trim() || 'Устройство',
        })
      );
      if (ydocRef.current) {
        const fullState = Y.encodeStateAsUpdate(ydocRef.current);
        ws.send(
          JSON.stringify({
            type: 'yjs-update',
            room: cleanRoom,
            clientId: clientIdRef.current,
            updateB64: uint8ToBase64(fullState),
          })
        );
      }
      onNotify(`LAN Sync (Yjs CRDT) подключён к комнате «${cleanRoom}».`);
    };

    ws.onmessage = (event) => {
      try {
        const msg = JSON.parse(String(event.data)) as {
          type?: string;
          room?: string;
          clientId?: string;
          updateB64?: string;
          peers?: LanPresencePeer[];
        };
        if (msg.type === 'presence' && Array.isArray(msg.peers)) {
          setPeers(msg.peers);
        } else if (msg.type === 'yjs-update' && msg.updateB64 && ydocRef.current) {
          if (msg.clientId === clientIdRef.current) return;
          isRemoteRef.current = true;
          try {
            Y.applyUpdate(ydocRef.current, base64ToUint8(msg.updateB64), 'remote');
          } finally {
            isRemoteRef.current = false;
          }
        }
      } catch {
        // Ignore malformed socket frames
      }
    };

    ws.onerror = () => {
      setWsStatus('disconnected');
    };

    ws.onclose = () => {
      setWsStatus('disconnected');
      setPeers([]);
    };
  };

  const handleSharedTextChange = (nextVal: string) => {
    setSharedText(nextVal);
    if (isRemoteRef.current || !ydocRef.current || !ytextRef.current) return;
    ydocRef.current.transact(() => {
      const ytext = ytextRef.current!;
      ytext.delete(0, ytext.length);
      ytext.insert(0, nextVal);
    }, 'local');
  };

  const handleToggleQr = async () => {
    if (showQr) {
      setShowQr(false);
      return;
    }
    const invite = `${window.location.origin}/?lanRoom=${encodeURIComponent(roomCode.trim())}`;
    const dataUrl = await generateQrCodeDataUrl(invite);
    setQrUrl(dataUrl);
    setShowQr(true);
  };

  const handleEncrypt = async () => {
    setVaultBusy(true);
    try {
      const env = await encryptVaultPayload(vaultNote, vaultPassword, {
        label: 'OmniOffice Vault Note',
      });
      setEncryptedJson(serializeVaultEnvelope(env));
      setDecryptedPreview('');
      onNotify(`Зашифровано (${env.cipher} · ${env.kdf}). Можно скачать файл .omnivault.`);
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Ошибка шифрования сейфа.');
    } finally {
      setVaultBusy(false);
    }
  };

  const handleDecrypt = async () => {
    if (!encryptedJson.trim()) {
      onNotify('Сначала зашифруйте данные или загрузите файл .omnivault.');
      return;
    }
    setVaultBusy(true);
    try {
      const env = parseVaultEnvelope(encryptedJson);
      const plain = await decryptVaultPayload(env, vaultPassword);
      setDecryptedPreview(plain);
      onNotify('Сейф успешно расшифрован и проверен тегом целостности GCM.');
    } catch (err) {
      setDecryptedPreview('');
      onNotify(err instanceof Error ? err.message : 'Не удалось расшифровать сейф.');
    } finally {
      setVaultBusy(false);
    }
  };

  const handleDownloadVault = () => {
    if (!encryptedJson.trim()) return;
    const blob = new Blob([encryptedJson], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `omnioffice_${new Date().toISOString().slice(0, 10)}.omnivault`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
    onNotify('Зашифрованный контейнер .omnivault сохранён.');
  };

  return (
    <div className="grid grid-cols-1 gap-6 lg:grid-cols-2">
      {/* Encrypted Local Vault */}
      <section
        aria-label="Зашифрованный сейф AES-256-GCM"
        className="rounded-lg border border-[#D8DDE6] dark:border-[#334155] bg-white dark:bg-[#1E293B] p-6 space-y-4"
      >
        <div className="flex items-start justify-between gap-3 border-b border-[#E2E5EC] dark:border-[#334155] pb-3">
          <div className="space-y-1">
            <div className="flex items-center gap-2 text-[#1E2430] dark:text-[#F1F5F9]">
              <Lock className="h-4 w-4 text-[#185ABD]" aria-hidden="true" />
              <h2 className="font-display text-base font-semibold">Сейф документов (AES-256-GCM)</h2>
            </div>
            <p className="text-xs text-[#525C6E] dark:text-[#CBD5E1]">
              100% локальное шифрование: Web Crypto (PBKDF2-SHA256) в браузере и Argon2id в Rust-сборке (.exe/.apk).
            </p>
          </div>
          <span className="font-mono text-[10px] font-semibold text-[#107C41] dark:text-[#34D399] whitespace-nowrap">
            Zero-Cloud
          </span>
        </div>

        <label className="block space-y-1 text-xs">
          <span className="font-semibold text-[#334155] dark:text-[#E2E8F0]">Пароль сейфа:</span>
          <input
            type="password"
            value={vaultPassword}
            onChange={(e) => setVaultPassword(e.target.value)}
            placeholder="Минимум 4 символа..."
            className="w-full rounded border border-[#CBD5E1] dark:border-[#475569] bg-white dark:bg-[#0F172A] px-3 py-2 text-xs text-[#1E2430] dark:text-[#F1F5F9] focus:border-[#185ABD] focus:outline-none"
          />
        </label>

        <label className="block space-y-1 text-xs">
          <span className="font-semibold text-[#334155] dark:text-[#E2E8F0]">Содержимое для шифрования:</span>
          <textarea
            rows={3}
            value={vaultNote}
            onChange={(e) => setVaultNote(e.target.value)}
            className="w-full rounded border border-[#CBD5E1] dark:border-[#475569] bg-white dark:bg-[#0F172A] px-3 py-2 text-xs text-[#1E2430] dark:text-[#F1F5F9] focus:border-[#185ABD] focus:outline-none"
          />
        </label>

        <input
          ref={vaultFileInputRef}
          type="file"
          accept=".omnivault,.json"
          className="hidden"
          onChange={async (e) => {
            const f = e.target.files?.[0];
            if (!f) return;
            const text = await f.text();
            setEncryptedJson(text);
            onNotify(`Загружен контейнер «${f.name}». Введите пароль и нажмите «Расшифровать».`);
            e.target.value = '';
          }}
        />

        <div className="flex flex-wrap gap-2 text-xs">
          <button
            type="button"
            disabled={vaultBusy}
            onClick={() => void handleEncrypt()}
            className="inline-flex items-center gap-1.5 rounded bg-[#185ABD] px-3 py-2 min-h-[38px] font-semibold text-white hover:bg-[#144A9C] disabled:opacity-50"
          >
            <ShieldCheck className="h-3.5 w-3.5" aria-hidden="true" />
            <span>Зашифровать</span>
          </button>
          <button
            type="button"
            disabled={vaultBusy || !encryptedJson}
            onClick={() => void handleDecrypt()}
            className="inline-flex items-center gap-1.5 rounded border border-[#107C41] dark:border-[#059669] bg-[#F0FDF4] dark:bg-[#064E3B]/50 px-3 py-2 min-h-[38px] font-semibold text-[#107C41] dark:text-[#6EE7B7] hover:bg-[#DCFCE7] dark:hover:bg-[#064E3B] disabled:opacity-50"
          >
            <Unlock className="h-3.5 w-3.5" aria-hidden="true" />
            <span>Расшифровать</span>
          </button>
          <button
            type="button"
            onClick={() => vaultFileInputRef.current?.click()}
            className="inline-flex items-center gap-1.5 rounded border border-[#CBD5E1] dark:border-[#475569] bg-white dark:bg-[#0F172A] px-3 py-2 min-h-[38px] font-medium text-[#334155] dark:text-[#E2E8F0] hover:bg-[#F8FAFC]"
          >
            <Upload className="h-3.5 w-3.5" aria-hidden="true" />
            <span>Открыть .omnivault</span>
          </button>
          {encryptedJson && (
            <button
              type="button"
              onClick={handleDownloadVault}
              className="inline-flex items-center gap-1.5 rounded border border-[#CBD5E1] dark:border-[#475569] bg-white dark:bg-[#0F172A] px-3 py-2 min-h-[38px] font-medium text-[#334155] dark:text-[#E2E8F0] hover:bg-[#F8FAFC]"
            >
              <Download className="h-3.5 w-3.5" aria-hidden="true" />
              <span>Скачать .omnivault</span>
            </button>
          )}
        </div>

        {encryptedJson && (
          <div className="rounded border border-[#E2E8F0] dark:border-[#334155] bg-[#F8FAFC] dark:bg-[#0F172A] p-2.5 text-[11px] font-mono break-all max-h-24 overflow-y-auto text-[#475569] dark:text-[#CBD5E1]">
            {encryptedJson.slice(0, 320)}…
          </div>
        )}

        {decryptedPreview && (
          <div className="rounded border border-[#BBF7D0] bg-[#F0FDF4] p-2.5 text-xs text-[#166534] flex items-start gap-2">
            <CheckCircle2 className="h-4 w-4 shrink-0 mt-0.5" aria-hidden="true" />
            <span className="whitespace-pre-wrap">{decryptedPreview}</span>
          </div>
        )}
      </section>

      {/* Real CRDT + LAN WebSocket Sync */}
      <section
        aria-label="LAN-синхронизация Yjs CRDT"
        className="rounded-lg border border-[#D8DDE6] dark:border-[#334155] bg-white dark:bg-[#1E293B] p-6 space-y-4"
      >
        <div className="flex items-start justify-between gap-3 border-b border-[#E2E5EC] dark:border-[#334155] pb-3">
          <div className="space-y-1">
            <div className="flex items-center gap-2 text-[#1E2430] dark:text-[#F1F5F9]">
              <Network className="h-4 w-4 text-[#464775] dark:text-[#A5B4FC]" aria-hidden="true" />
              <h2 className="font-display text-base font-semibold">Офлайн CRDT &amp; LAN-синхронизация (Yjs)</h2>
            </div>
            <p className="text-xs text-[#525C6E] dark:text-[#CBD5E1]">
              Реальная совместная работа через <code className="font-mono">Yjs + y-indexeddb + WebSocket (/lan-sync)</code> без облака.
            </p>
          </div>
          <span
            className={`inline-flex items-center gap-1 font-mono text-[10px] font-semibold whitespace-nowrap ${
              wsStatus === 'connected'
                ? 'text-[#16A34A]'
                : wsStatus === 'connecting'
                  ? 'text-[#D97706]'
                  : 'text-[#64748B]'
            }`}
          >
            {wsStatus === 'connected' ? (
              <Wifi className="h-3.5 w-3.5" aria-hidden="true" />
            ) : (
              <WifiOff className="h-3.5 w-3.5" aria-hidden="true" />
            )}
            <span>
              {wsStatus === 'connected'
                ? 'Онлайн'
                : wsStatus === 'connecting'
                  ? 'Подключение…'
                  : 'Офлайн'}
            </span>
          </span>
        </div>

        <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5 text-xs">
          <label className="space-y-1">
            <span className="font-semibold text-[#334155] dark:text-[#E2E8F0]">Код комнаты (LAN):</span>
            <input
              type="text"
              value={roomCode}
              onChange={(e) => setRoomCode(e.target.value)}
              className="w-full rounded border border-[#CBD5E1] dark:border-[#475569] bg-white dark:bg-[#0F172A] px-3 py-1.5 font-mono text-xs text-[#1E2430] dark:text-[#F1F5F9]"
            />
          </label>
          <label className="space-y-1">
            <span className="font-semibold text-[#334155] dark:text-[#E2E8F0]">Имя устройства:</span>
            <input
              type="text"
              value={peerLabel}
              onChange={(e) => setPeerLabel(e.target.value)}
              className="w-full rounded border border-[#CBD5E1] dark:border-[#475569] bg-white dark:bg-[#0F172A] px-3 py-1.5 text-xs text-[#1E2430] dark:text-[#F1F5F9]"
            />
          </label>
        </div>

        <div className="flex flex-wrap items-center gap-2 text-xs">
          {wsStatus === 'connected' ? (
            <button
              type="button"
              onClick={disconnectLan}
              className="inline-flex items-center gap-1.5 rounded border border-[#DC2626] bg-[#FEF2F2] px-3 py-2 min-h-[38px] font-semibold text-[#B91C1C]"
            >
              <WifiOff className="h-3.5 w-3.5" aria-hidden="true" />
              <span>Отключиться</span>
            </button>
          ) : (
            <button
              type="button"
              onClick={connectLan}
              className="inline-flex items-center gap-1.5 rounded bg-[#464775] px-3 py-2 min-h-[38px] font-semibold text-white hover:bg-[#373861]"
            >
              <Wifi className="h-3.5 w-3.5" aria-hidden="true" />
              <span>Подключить комнату</span>
            </button>
          )}
          <button
            type="button"
            onClick={() => void handleToggleQr()}
            className="inline-flex items-center gap-1.5 rounded border border-[#CBD5E1] dark:border-[#475569] bg-white dark:bg-[#0F172A] px-3 py-2 min-h-[38px] font-medium text-[#334155] dark:text-[#E2E8F0]"
          >
            <QrCode className="h-3.5 w-3.5 text-[#185ABD]" aria-hidden="true" />
            <span>QR для телефона</span>
          </button>
          {wsStatus === 'connected' && (
            <span className="inline-flex items-center gap-1 text-[11px] text-[#525C6E] dark:text-[#CBD5E1] font-mono">
              <Users className="h-3.5 w-3.5" aria-hidden="true" />
              <span>Участников: {Math.max(1, peers.length)}</span>
            </span>
          )}
          {pendingOfflineDeltas > 0 && wsStatus !== 'connected' && (
            <span className="font-mono text-[11px] text-[#B45309]">
              В локальной очереди (IndexedDB): {pendingOfflineDeltas}
            </span>
          )}
        </div>

        {showQr && qrUrl && (
          <div className="flex items-center gap-3 rounded border border-[#E2E8F0] dark:border-[#334155] bg-[#F8FAFC] dark:bg-[#0F172A] p-3">
            <img src={qrUrl} alt="QR-код комнаты LAN Sync" className="h-24 w-24 rounded border bg-white p-1" />
            <div className="text-xs space-y-1 text-[#475569] dark:text-[#CBD5E1]">
              <div className="font-semibold text-[#1E2430] dark:text-[#F1F5F9]">Подключение второго устройства</div>
              <p>Отсканируйте код с телефона в одной сети Wi-Fi, чтобы войти в комнату <code className="font-mono">{roomCode}</code>.</p>
            </div>
          </div>
        )}

        <label className="block space-y-1 text-xs">
          <span className="font-semibold text-[#334155] dark:text-[#E2E8F0]">
            Общий CRDT-буфер (автосохранение в IndexedDB):
          </span>
          <textarea
            rows={3}
            value={sharedText}
            onChange={(e) => handleSharedTextChange(e.target.value)}
            className="w-full rounded border border-[#CBD5E1] dark:border-[#475569] bg-white dark:bg-[#0F172A] px-3 py-2 text-xs text-[#1E2430] dark:text-[#F1F5F9] focus:border-[#464775] focus:outline-none"
          />
        </label>
      </section>
    </div>
  );
}
