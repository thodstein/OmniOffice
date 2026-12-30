# OmniOffice v2.1 — Архитектурный план и статус реализации

## Реализованные подсистемы (Windows `.exe`/`.msi`, Android `.apk` без GMS, PWA)

1. **Нативное ядро Rust + Tauri v2 (`src-tauri/`)**:
   - Чтение и запись таблиц `.xlsx`/`.xls`/`.ods` через `calamine` + `rust_xlsxwriter`.
   - Ассоциации файлов ОС (`.docx`, `.xlsx`, `.xls`, `.ods`, `.pptx`, `.csv`, `.omnioffice`), single-instance перехват открываемого файла и глобальный хоткей голоса `Alt+Shift+V`.
   - Прямое сохранение на диск («Сохранить как» / перезапись исходного файла) через `tauri-plugin-dialog` + `tauri-plugin-fs`.
   - Шифрованный сейф **AES-256-GCM + Argon2id** и автообновление из `thodstein/OmniOffice/releases`.
2. **OmniWord Pro**:
   - WYSIWYG-редактор TipTap, оффлайн-проверка орфографии RU+EN (**`nspell` / Hunspell**), точный попиксельный предпросмотр `.docx` (**`docx-preview`**), трекинг правок, сноски, оглавление, счета с НДС, экспорт `.docx`/`.pdf`/`.html`.
3. **OmniExcel Pro**:
   - 450+ формул **HyperFormula**, виртуальная таблица 100K строк (`@tanstack/react-virtual` + Web Worker), сводные таблицы, SQL Power Query (**AlaSQL**), диаграммы **Chart.js** и **ECharts BI**, OCR чеков (**Tesseract.js**).
4. **OmniSlides & Студия блок-схем (Visio/BPMN)**:
   - Редактор презентаций 16:9 / 4:3, режим докладчика с таймером и голосовым суфлёром, векторная студия **Konva** + **Студия блок-схем/BPMN** с коннекторами и вставкой SVG в Word и PowerPoint.
5. **Голосовое управление (20 команд) + Оффлайн Whisper**:
   - 20 сквозных голосовых команд для всего пакета с переключением движка: **Web Speech API** или **полностью оффлайн-Whisper (`@huggingface/transformers` WASM/ONNX)**.
6. **Синхронизация без Google + Библиотека и Аудит**:
   - **QR-код P2P/LAN синхронизация** (Windows ↔ Android) поверх **Yjs CRDT + WebSocket**, прямой **WebDAV-клиент** (Nextcloud / Яндекс.Диск / NAS), библиотека **«Мои документы»** (`Ctrl+O`), **Инспектор готовности пакета** и **Режим фокуса** (`Ctrl+Shift+F`).
