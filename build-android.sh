#!/usr/bin/env bash
set -euo pipefail

echo "=== OmniOffice Native Android APK Build (Rust + Tauri v2) ==="

if ! command -v cargo >/dev/null 2>&1; then
  echo "Ошибка: Rust (cargo) не установлен. Установите с https://rustup.rs" >&2
  exit 1
fi

if [ -z "${ANDROID_HOME:-}" ] || [ -z "${NDK_HOME:-}" ]; then
  echo "Ошибка: задайте переменные окружения ANDROID_HOME и NDK_HOME (Android SDK + NDK)." >&2
  exit 1
fi

echo "[1/4] Подключение Rust Android targets (aarch64, armv7)..."
rustup target add aarch64-linux-android armv7-linux-androideabi

echo "[2/4] Установка npm-зависимостей и сборка интерфейса..."
npm install
npm run build

if [ ! -d "src-tauri/gen/android" ]; then
  echo "[3/4] Инициализация Android-проекта Tauri v2..."
  npx --yes @tauri-apps/cli@2 android init --ci
else
  echo "[3/4] Android-проект уже инициализирован."
fi

echo "[4/4] Сборка APK (без Google Play Services)..."
npx --yes @tauri-apps/cli@2 android build --apk

echo ""
echo "Готово! APK-файлы находятся в:"
echo "  src-tauri/gen/android/app/build/outputs/apk/universal/release/"
