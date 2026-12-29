use serde::Serialize;
use std::fs;
use std::io::{Cursor, Read, Write};
use std::path::Path;
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipWriter};

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct WorkspaceStats {
    pub file_count: usize,
    pub total_bytes: u64,
    pub docx_count: usize,
    pub xlsx_count: usize,
    pub pptx_count: usize,
}

const ALLOWED_BUNDLE_EXTS: &[&str] = &["docx", "xlsx", "pptx", "json", "csv", "txt", "md"];

/// Fast metadata inspection of the native OmniOffice workspace folder.
pub fn inspect_workspace_stats(dir: &Path) -> Result<WorkspaceStats, String> {
    if !dir.exists() {
        return Ok(WorkspaceStats {
            file_count: 0,
            total_bytes: 0,
            docx_count: 0,
            xlsx_count: 0,
            pptx_count: 0,
        });
    }

    let entries = fs::read_dir(dir)
        .map_err(|e| format!("Не удалось прочитать каталог рабочей области: {e}"))?;

    let mut stats = WorkspaceStats {
        file_count: 0,
        total_bytes: 0,
        docx_count: 0,
        xlsx_count: 0,
        pptx_count: 0,
    };

    for entry_res in entries {
        let entry = match entry_res {
            Ok(item) => item,
            Err(_) => continue,
        };
        let path = entry.path();
        if !path.is_file() {
            continue;
        }
        let name = entry.file_name().to_string_lossy().to_string();
        if name.starts_with('.') {
            continue;
        }
        let size = entry.metadata().map(|m| m.len()).unwrap_or(0);
        stats.file_count += 1;
        stats.total_bytes = stats.total_bytes.saturating_add(size);

        if let Some(ext) = path.extension().and_then(|e| e.to_str()) {
            match ext.to_ascii_lowercase().as_str() {
                "docx" => stats.docx_count += 1,
                "xlsx" => stats.xlsx_count += 1,
                "pptx" => stats.pptx_count += 1,
                _ => {}
            }
        }
    }

    Ok(stats)
}

/// Compresses all office documents in the native workspace directory into a single ZIP buffer
/// using streaming reads so memory usage stays minimal on Windows and Android.
pub fn export_workspace_bundle_zip(dir: &Path) -> Result<Vec<u8>, String> {
    if !dir.exists() {
        return Err("Каталог рабочей области OmniOffice пока пуст.".to_string());
    }

    let entries = fs::read_dir(dir)
        .map_err(|e| format!("Не удалось открыть каталог для архивации: {e}"))?;

    let mut cursor = Cursor::new(Vec::new());
    let options = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
    let mut added_files = 0usize;

    {
        let mut zip = ZipWriter::new(&mut cursor);
        let mut chunk_buf = [0u8; 16384];

        for entry_res in entries {
            let entry = match entry_res {
                Ok(item) => item,
                Err(_) => continue,
            };
            let path = entry.path();
            if !path.is_file() {
                continue;
            }
            let file_name = entry.file_name().to_string_lossy().to_string();
            if file_name.starts_with('.') {
                continue;
            }
            let ext = path
                .extension()
                .and_then(|e| e.to_str())
                .map(|s| s.to_ascii_lowercase())
                .unwrap_or_default();
            if !ALLOWED_BUNDLE_EXTS.contains(&ext.as_str()) {
                continue;
            }

            let mut file = fs::File::open(&path)
                .map_err(|e| format!("Ошибка чтения «{file_name}» при архивации: {e}"))?;
            let zip_entry_name = format!("OmniOffice/{file_name}");
            zip.start_file(&zip_entry_name, options)
                .map_err(|e| format!("Ошибка добавления «{file_name}» в ZIP: {e}"))?;

            loop {
                let n = file
                    .read(&mut chunk_buf)
                    .map_err(|e| format!("Ошибка чтения потока «{file_name}»: {e}"))?;
                if n == 0 {
                    break;
                }
                zip.write_all(&chunk_buf[..n])
                    .map_err(|e| format!("Ошибка записи ZIP для «{file_name}»: {e}"))?;
            }
            added_files += 1;
        }

        if added_files == 0 {
            return Err("В локальной папке OmniOffice нет документов для архивации.".to_string());
        }

        zip.finish()
            .map_err(|e| format!("Ошибка финализации ZIP-архива: {e}"))?;
    }

    Ok(cursor.into_inner())
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct FileIntegrityEntry {
    pub name: String,
    pub size_bytes: u64,
    pub fnv1a_64_hex: String,
    pub valid_openxml_header: bool,
}

/// Computes deterministic streaming FNV-1a 64-bit checksums and validates OpenXML PK ZIP signatures
/// for every office document in the workspace directory with constant 16 KB memory overhead.
pub fn verify_workspace_integrity(dir: &Path) -> Result<Vec<FileIntegrityEntry>, String> {
    if !dir.exists() {
        return Ok(Vec::new());
    }

    let entries = fs::read_dir(dir)
        .map_err(|e| format!("Не удалось открыть каталог для проверки целостности: {e}"))?;

    let mut report = Vec::new();
    let mut chunk_buf = [0u8; 16384];

    for entry_res in entries {
        let entry = match entry_res {
            Ok(item) => item,
            Err(_) => continue,
        };
        let path = entry.path();
        if !path.is_file() {
            continue;
        }
        let name = entry.file_name().to_string_lossy().to_string();
        if name.starts_with('.') {
            continue;
        }
        let ext = path
            .extension()
            .and_then(|e| e.to_str())
            .map(|s| s.to_ascii_lowercase())
            .unwrap_or_default();
        if !ALLOWED_BUNDLE_EXTS.contains(&ext.as_str()) {
            continue;
        }

        let mut file = fs::File::open(&path)
            .map_err(|e| format!("Ошибка чтения «{name}» при проверке целостности: {e}"))?;
        let mut hash: u64 = 0xcbf29ce484222325;
        let mut total_bytes: u64 = 0;
        let mut header = [0u8; 4];
        let mut header_filled = 0usize;

        loop {
            let n = file
                .read(&mut chunk_buf)
                .map_err(|e| format!("Ошибка потока чтения «{name}»: {e}"))?;
            if n == 0 {
                break;
            }
            if header_filled < 4 {
                let take = (4 - header_filled).min(n);
                header[header_filled..header_filled + take].copy_from_slice(&chunk_buf[..take]);
                header_filled += take;
            }
            for &b in &chunk_buf[..n] {
                hash ^= b as u64;
                hash = hash.wrapping_mul(0x100000001b3);
            }
            total_bytes = total_bytes.saturating_add(n as u64);
        }

        let is_openxml = matches!(ext.as_str(), "docx" | "xlsx" | "pptx");
        let valid_openxml_header = if is_openxml {
            header_filled >= 2 && header[0] == b'P' && header[1] == b'K'
        } else {
            total_bytes > 0
        };

        report.push(FileIntegrityEntry {
            name,
            size_bytes: total_bytes,
            fnv1a_64_hex: format!("{hash:016x}"),
            valid_openxml_header,
        });
    }

    report.sort_by(|a, b| a.name.cmp(&b.name));
    Ok(report)
}

/// Creates a timestamped ZIP snapshot of the entire OmniOffice workspace inside `dir/.snapshots/`
/// using atomic write semantics so backups are never partially written.
pub fn create_backup_snapshot(dir: &Path) -> Result<String, String> {
    let zip_bytes = export_workspace_bundle_zip(dir)?;
    let snap_dir = dir.join(".snapshots");
    fs::create_dir_all(&snap_dir)
        .map_err(|e| format!("Не удалось создать папку снимков .snapshots: {e}"))?;
    let unix_secs = std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .map(|d| d.as_secs())
        .unwrap_or(0);
    let file_name = format!("omnioffice_snapshot_{unix_secs}.zip");
    let target = snap_dir.join(&file_name);
    let tmp = snap_dir.join(format!(".{file_name}.tmp"));
    fs::write(&tmp, &zip_bytes)
        .map_err(|e| format!("Ошибка записи снимка «{file_name}»: {e}"))?;
    fs::rename(&tmp, &target)
        .map_err(|e| format!("Ошибка финализации снимка «{file_name}»: {e}"))?;
    Ok(target.to_string_lossy().to_string())
}


