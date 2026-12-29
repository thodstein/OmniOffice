$ErrorActionPreference = "Stop"

Write-Host "=== OmniOffice Native Windows Build (Rust + Tauri v2) ===" -ForegroundColor Cyan

if (-not (Get-Command cargo -ErrorAction SilentlyContinue)) {
  Write-Error "Rust (cargo) не найден. Установите с https://rustup.rs и перезапустите PowerShell."
}
if (-not (Get-Command npm -ErrorAction SilentlyContinue)) {
  Write-Error "Node.js (npm) не найден. Установите Node.js 20 LTS с https://nodejs.org."
}

Write-Host "[1/3] Установка npm-зависимостей..."
npm install

Write-Host "[2/3] Сборка фронтенда (Vite)..."
npm run build

Write-Host "[3/3] Компиляция нативного Windows-приложения (.exe / .msi) через Rust..."
npx --yes @tauri-apps/cli@2 build

Write-Host ""
Write-Host "Готово! Установщики находятся в:" -ForegroundColor Green
Write-Host "  src-tauri\target\release\bundle\nsis\  (.exe)"
Write-Host "  src-tauri\target\release\bundle\msi\   (.msi)"
