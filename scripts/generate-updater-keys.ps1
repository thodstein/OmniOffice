# Автоматическая генерация пары ключей подписи Ed25519 для OmniOffice Auto-Updater (Windows)
param([string]$OutDir = ".tauri-keys")

New-Item -ItemType Directory -Force -Path $OutDir | Out-Null
Write-Host "Генерация ключей подписи OmniOffice в $OutDir..." -ForegroundColor Cyan
npx --yes @tauri-apps/cli@2 signer generate -w "$OutDir\omnioffice.key"

Write-Host ""
Write-Host "Готово!" -ForegroundColor Green
Write-Host "1. Публичный ключ ($OutDir\omnioffice.key.pub) вставьте в src-tauri/tauri.conf.json -> plugins.updater.pubkey"
Write-Host "2. Приватный ключ ($OutDir\omnioffice.key) добавьте в GitHub Secrets -> TAURI_SIGNING_PRIVATE_KEY"
Write-Host "3. Не загружайте файл .key в репозиторий Git!"
