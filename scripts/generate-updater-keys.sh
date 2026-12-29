#!/usr/bin/env bash
set -euo pipefail

# Автоматическая генерация пары ключей подписи Ed25519 для Tauri v2 Updater
# Приватный ключ хранится ТОЛЬКО локально или в GitHub Secrets (TAURI_SIGNING_PRIVATE_KEY).
OUT_DIR="${1:-.tauri-keys}"
mkdir -p "$OUT_DIR"

echo "Генерация ключей подписи OmniOffice Auto-Updater в ${OUT_DIR}..."
npx --yes @tauri-apps/cli@2 signer generate -w "${OUT_DIR}/omnioffice.key"

echo "Готово!"
echo "1. Публичный ключ (${OUT_DIR}/omnioffice.key.pub) вставьте в src-tauri/tauri.conf.json -> plugins.updater.pubkey"
echo "2. Приватный ключ (${OUT_DIR}/omnioffice.key) добавьте в GitHub Secrets как TAURI_SIGNING_PRIVATE_KEY"
echo "3. Не коммитьте приватный ключ в Git!"
