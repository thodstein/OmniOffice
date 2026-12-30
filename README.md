# OmniOffice v2.1 — Автономный офисный пакет на Rust + Tauri v2

**OmniOffice** — кроссплатформенный офисный пакет (Windows `.exe`/`.msi`, Android `.apk` без GMS и веб-версия PWA), объединяющий **Word**, **Excel**, **PowerPoint**, **Студию векторных блок-схем (Visio/BPMN)**, **PDF Studio Pro**, **ИИ Copilot** и **20 голосовых команд с оффлайн-Whisper**.

[![Build & Release](https://github.com/thodstein/OmniOffice/actions/workflows/build-windows-android.yml/badge.svg)](https://github.com/thodstein/OmniOffice/actions/workflows/build-windows-android.yml)

## Скачать готовые сборки
Перейдите во вкладку [**Releases**](https://github.com/thodstein/OmniOffice/releases) для загрузки:
- **Windows (`OmniOffice_*_x64-setup.exe` / `.msi`)** — нативное приложение Tauri v2 (~20–35 МБ ОЗУ, ассоциация `.docx`/`.xlsx`/`.pptx`, глобальный хоткей голоса `Alt+Shift+V`).
- **Android (`app-universal-release.apk`)** — автономное приложение ARM64 без Google Play Services.

## Ключевые модули и технологии

| Модуль | Возможности и Open-Source движки |
|---|---|
| **OmniWord (`.docx`)** | TipTap WYSIWYG, таблицы, чек-листы, Track Changes, сноски, оглавление, счета с НДС, **точный попиксельный предпросмотр `.docx` (`docx-preview`)**, **оффлайн-орфография RU+EN (`nspell` / Hunspell)**, экспорт `.docx`/`.pdf`/`.html`. |
| **OmniExcel (`.xlsx`/`.ods`)** | 450+ формул (**HyperFormula** EN+RU), 100K виртуальная сетка (`@tanstack/react-virtual` + Web Worker), сводные таблицы, **AlaSQL** Power Query, **Chart.js** и **ECharts BI**, **Rust-парсер/экспортёр `calamine` + `rust_xlsxwriter`**, OCR чеков (**Tesseract.js**). |
| **OmniSlides (`.pptx`)** | 16:9 / 4:3 редактор, 6 тем, режим докладчика с таймером и суфлёром, **Konva** векторный холст, формулы **KaTeX**, схемы **Mermaid**, экспорт в нативный `.pptx` (`PptxGenJS`) и PDF. |
| **Студия схем (Visio/BPMN)** | Интерактивный редактор блок-схем, архитектур и оргструктур со стрелками-коннекторами, шаблонами и мгновенной вставкой векторного SVG в Word и PowerPoint. |
| **Голос (20 команд) + Whisper** | 20 голосовых команд для Word, Excel, Slides и навигации (`Alt+V`), выбор движка: **Браузерный Web Speech API** или **полностью оффлайн-Whisper (`@huggingface/transformers` WASM/ONNX)**. |
| **ИИ Copilot & Инспектор** | Прямые команды редактирования документа с откатом, 28 пресетов ИИ-Студии (Gemini Free + локальный Ollama/Windows AI), единый **Инспектор готовности пакета** и локальная библиотека **«Мои документы»** (`Ctrl+O`). |
| **Синхронизация и Сейф** | **QR-код P2P/LAN синхронизация** Windows ↔ Android поверх **Yjs CRDT + WebSocket**, прямой клиент **WebDAV** (Nextcloud / Яндекс.Диск / NAS), шифрованный сейф **AES-256-GCM + Argon2id**. |

## Быстрый старт (разработка и тесты)

```bash
# Установка зависимостей (Node.js 22+)
npm install --legacy-peer-deps

# Запуск локального сервера (http://localhost:3000)
npm run dev

# Проверка типов и прогон всех автотестов
npm run lint
npx --yes tsx --test src/utils/*.test.ts

# Сборка фронтенда
npm run build
```

## Сборка нативных приложений (Windows и Android)

```powershell
# Windows (.exe / .msi)
.\build-windows.ps1
```

```bash
# Android (.apk, без Google Play Services)
./build-android.sh
```

Либо запустите автоматическую облачную сборку через **GitHub Actions → Release OmniOffice (One-Click APK & Windows)**.

## Лицензия
Распространяется под лицензией [MIT](./LICENSE).
