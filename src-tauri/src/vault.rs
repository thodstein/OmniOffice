use aes_gcm::{
    aead::{Aead, KeyInit},
    Aes256Gcm, Nonce,
};
use argon2::Argon2;
use base64::{engine::general_purpose::STANDARD as B64, Engine};
use rand::RngCore;
use serde::{Deserialize, Serialize};

#[derive(Debug, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct EncryptedVaultEnvelope {
    pub version: u8,
    pub kdf: String,
    pub salt_b64: String,
    pub nonce_b64: String,
    pub ciphertext_b64: String,
}

fn derive_key(password: &str, salt: &[u8]) -> Result<[u8; 32], String> {
    if password.len() < 4 {
        return Err("Мастер-пароль должен содержать минимум 4 символа.".to_string());
    }
    let mut key = [0u8; 32];
    Argon2::default()
        .hash_password_into(password.as_bytes(), salt, &mut key)
        .map_err(|e| format!("Ошибка генерации ключа Argon2id: {e}"))?;
    Ok(key)
}

#[tauri::command]
pub fn encrypt_vault_blob_native(
    plaintext: String,
    password: String,
) -> Result<EncryptedVaultEnvelope, String> {
    let mut salt = [0u8; 16];
    let mut nonce_bytes = [0u8; 12];
    let mut rng = rand::thread_rng();
    rng.fill_bytes(&mut salt);
    rng.fill_bytes(&mut nonce_bytes);

    let key = derive_key(&password, &salt)?;
    let cipher = Aes256Gcm::new_from_slice(&key)
        .map_err(|e| format!("Ошибка инициализации AES-256-GCM: {e}"))?;
    let nonce = Nonce::from_slice(&nonce_bytes);
    let ciphertext = cipher
        .encrypt(nonce, plaintext.as_bytes())
        .map_err(|e| format!("Ошибка шифрования сейфа: {e}"))?;

    Ok(EncryptedVaultEnvelope {
        version: 1,
        kdf: "argon2id".to_string(),
        salt_b64: B64.encode(salt),
        nonce_b64: B64.encode(nonce_bytes),
        ciphertext_b64: B64.encode(ciphertext),
    })
}

#[tauri::command]
pub fn decrypt_vault_blob_native(
    envelope: EncryptedVaultEnvelope,
    password: String,
) -> Result<String, String> {
    let salt = B64
        .decode(envelope.salt_b64.as_bytes())
        .map_err(|_| "Повреждена соль зашифрованного сейфа.".to_string())?;
    let nonce_bytes = B64
        .decode(envelope.nonce_b64.as_bytes())
        .map_err(|_| "Повреждён nonce зашифрованного сейфа.".to_string())?;
    let ciphertext = B64
        .decode(envelope.ciphertext_b64.as_bytes())
        .map_err(|_| "Повреждены зашифрованные данные.".to_string())?;

    let key = derive_key(&password, &salt)?;
    let cipher = Aes256Gcm::new_from_slice(&key)
        .map_err(|e| format!("Ошибка инициализации AES-256-GCM: {e}"))?;
    let nonce = Nonce::from_slice(&nonce_bytes);
    let plaintext = cipher
        .decrypt(nonce, ciphertext.as_ref())
        .map_err(|_| "Неверный мастер-пароль или повреждённый файл сейфа.".to_string())?;

    String::from_utf8(plaintext)
        .map_err(|_| "Не удалось декодировать расшифрованный текст UTF-8.".to_string())
}
