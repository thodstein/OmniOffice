import { isNativeTauriRuntime } from '../services/nativeBridge';

export interface OmniVaultEnvelope {
  format: 'omnioffice-vault-v2';
  kdf: 'PBKDF2-SHA256' | 'Argon2id-Native';
  cipher: 'AES-256-GCM';
  iterations: number;
  saltB64: string;
  ivB64: string;
  ciphertextB64: string;
  createdAt: string;
  label?: string;
}

const DEFAULT_ITERATIONS = 120_000;

function bytesToBase64(bytes: Uint8Array): string {
  if (typeof Buffer !== 'undefined') {
    return Buffer.from(bytes).toString('base64');
  }
  let binary = '';
  for (let i = 0; i < bytes.length; i++) {
    binary += String.fromCharCode(bytes[i]);
  }
  return btoa(binary);
}

function base64ToBytes(b64: string): Uint8Array {
  if (typeof Buffer !== 'undefined') {
    return new Uint8Array(Buffer.from(b64, 'base64'));
  }
  const binary = atob(b64);
  const out = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    out[i] = binary.charCodeAt(i);
  }
  return out;
}

function getSubtleCrypto(): SubtleCrypto {
  const c = globalThis.crypto;
  if (!c?.subtle) {
    throw new Error('Web Crypto API (AES-256-GCM) недоступен в текущей среде.');
  }
  return c.subtle;
}

function toArrayBuffer(view: Uint8Array): ArrayBuffer {
  return view.buffer.slice(view.byteOffset, view.byteOffset + view.byteLength) as ArrayBuffer;
}

async function deriveAesKey(
  passphrase: string,
  salt: Uint8Array,
  iterations: number
): Promise<CryptoKey> {
  const subtle = getSubtleCrypto();
  const encoder = new TextEncoder();
  const baseKey = await subtle.importKey(
    'raw',
    encoder.encode(passphrase),
    'PBKDF2',
    false,
    ['deriveKey']
  );
  return subtle.deriveKey(
    {
      name: 'PBKDF2',
      salt: toArrayBuffer(salt),
      iterations,
      hash: 'SHA-256',
    },
    baseKey,
    { name: 'AES-GCM', length: 256 },
    false,
    ['encrypt', 'decrypt']
  );
}

/**
 * Encrypts plaintext UTF-8 content into a portable AES-256-GCM vault envelope.
 * Uses PBKDF2-SHA256 (120k iterations) in browser/Node, or delegates to Rust
 * Argon2id + AES-256-GCM when running inside native Tauri v2 desktop/mobile.
 */
export async function encryptVaultPayload(
  plaintext: string,
  passphrase: string,
  options?: { label?: string; iterations?: number }
): Promise<OmniVaultEnvelope> {
  const cleanPass = passphrase.trim();
  if (cleanPass.length < 4) {
    throw new Error('Пароль сейфа должен содержать минимум 4 символа.');
  }

  if (isNativeTauriRuntime() && typeof window !== 'undefined') {
    const tauriInvoke = (window as unknown as {
      __TAURI__?: { core?: { invoke: <T>(cmd: string, args?: Record<string, unknown>) => Promise<T> } };
    }).__TAURI__?.core?.invoke;
    if (tauriInvoke) {
      const nativeBlob = await tauriInvoke<string>('encrypt_vault_blob_native', {
        plaintext,
        password: cleanPass,
      });
      return {
        format: 'omnioffice-vault-v2',
        kdf: 'Argon2id-Native',
        cipher: 'AES-256-GCM',
        iterations: 1,
        saltB64: '',
        ivB64: '',
        ciphertextB64: nativeBlob,
        createdAt: new Date().toISOString(),
        label: options?.label,
      };
    }
  }

  const subtle = getSubtleCrypto();
  const iterations = Math.max(10_000, options?.iterations ?? DEFAULT_ITERATIONS);
  const salt = globalThis.crypto.getRandomValues(new Uint8Array(16));
  const iv = globalThis.crypto.getRandomValues(new Uint8Array(12));
  const key = await deriveAesKey(cleanPass, salt, iterations);
  const encoded = new TextEncoder().encode(plaintext);

  const encryptedBuffer = await subtle.encrypt(
    { name: 'AES-GCM', iv: toArrayBuffer(iv) },
    key,
    encoded
  );

  return {
    format: 'omnioffice-vault-v2',
    kdf: 'PBKDF2-SHA256',
    cipher: 'AES-256-GCM',
    iterations,
    saltB64: bytesToBase64(salt),
    ivB64: bytesToBase64(iv),
    ciphertextB64: bytesToBase64(new Uint8Array(encryptedBuffer)),
    createdAt: new Date().toISOString(),
    label: options?.label,
  };
}

/**
 * Decrypts a portable AES-256-GCM OmniVault envelope using the user passphrase.
 * Rejects tampered ciphertext or wrong passwords via GCM authentication tag check.
 */
export async function decryptVaultPayload(
  envelope: OmniVaultEnvelope,
  passphrase: string
): Promise<string> {
  if (!envelope || envelope.format !== 'omnioffice-vault-v2' || envelope.cipher !== 'AES-256-GCM') {
    throw new Error('Неподдерживаемый формат файла сейфа .omnivault.');
  }
  const cleanPass = passphrase.trim();
  if (!cleanPass) {
    throw new Error('Введите пароль для расшифровки сейфа.');
  }

  if (envelope.kdf === 'Argon2id-Native') {
    if (!isNativeTauriRuntime() || typeof window === 'undefined') {
      throw new Error('Этот сейф создан в нативном Rust-приложении (Argon2id). Откройте его в Windows .exe или Android .apk.');
    }
    const tauriInvoke = (window as unknown as {
      __TAURI__?: { core?: { invoke: <T>(cmd: string, args?: Record<string, unknown>) => Promise<T> } };
    }).__TAURI__?.core?.invoke;
    if (!tauriInvoke) {
      throw new Error('Нативный модуль шифрования Rust недоступен.');
    }
    return tauriInvoke<string>('decrypt_vault_blob_native', {
      blobB64: envelope.ciphertextB64,
      password: cleanPass,
    });
  }

  const subtle = getSubtleCrypto();
  const salt = base64ToBytes(envelope.saltB64);
  const iv = base64ToBytes(envelope.ivB64);
  const ciphertext = base64ToBytes(envelope.ciphertextB64);
  const key = await deriveAesKey(cleanPass, salt, envelope.iterations || DEFAULT_ITERATIONS);

  try {
    const plainBuffer = await subtle.decrypt(
      { name: 'AES-GCM', iv: toArrayBuffer(iv) },
      key,
      toArrayBuffer(ciphertext)
    );
    return new TextDecoder().decode(plainBuffer);
  } catch {
    throw new Error('Неверный пароль или повреждённый архив сейфа (AES-256-GCM tag mismatch).');
  }
}

export function serializeVaultEnvelope(envelope: OmniVaultEnvelope): string {
  return JSON.stringify(envelope, null, 2);
}

export function parseVaultEnvelope(rawJson: string): OmniVaultEnvelope {
  const parsed = JSON.parse(rawJson) as Partial<OmniVaultEnvelope>;
  if (
    parsed.format !== 'omnioffice-vault-v2' ||
    parsed.cipher !== 'AES-256-GCM' ||
    typeof parsed.ciphertextB64 !== 'string'
  ) {
    throw new Error('Файл не является корректным зашифрованным контейнером OmniVault v2.');
  }
  return parsed as OmniVaultEnvelope;
}
