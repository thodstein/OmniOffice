use serde::Serialize;
use std::fs;
use std::path::{Component, Path, PathBuf};
use std::time::UNIX_EPOCH;
use tauri::{AppHandle, Manager};

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct WorkspaceFileMeta {
    pub name: String,
    pub path: String,
    pub size_bytes: u64,
    pub modified_ms: u64,
    pub extension: String,
}

pub fn resolve_workspace_dir(app: &AppHandle) -> Result<PathBuf, String> {
    let base = app
        .path()
        .document_dir()
        .or_else(|_| app.path().app_data_dir())
        .map_err(|e| format!("Не удалось определить папку документов: {e}"))?;

    let dir = base.join("OmniOffice");
    if !dir.exists() {
        fs::create_dir_all(&dir)
            .map_err(|e| format!("Не удалось создать рабочую папку OmniOffice: {e}"))?;
    }
    Ok(dir)
}

pub fn sanitize_filename(name: &str) -> Result<String, String> {
    let trimmed = name.trim();
    if trimmed.is_empty() {
        return Err("Имя файла не может быть пустым".to_string());
    }
    let path = Path::new(trimmed);
    let mut parts = Vec::new();
    for comp in path.components() {
        match comp {
            Component::Normal(seg) => {
                let s = seg.to_string_lossy();
                let cleaned: String = s
                    .chars()
                    .filter(|c| !matches!(c, '<' | '>' | ':' | '"' | '/' | '\\' | '|' | '?' | '*'))
                    .collect();
                if !cleaned.is_empty() {
                    parts.push(cleaned);
                }
            }
            _ => return Err("Недопустимый путь файла".to_string()),
        }
    }
    if parts.len() != 1 {
        return Err("Укажите только имя файла без подкаталогов".to_string());
    }
    Ok(parts.remove(0))
}

pub fn atomic_write_bytes(target: &Path, bytes: &[u8]) -> Result<(), String> {
    let parent = target
        .parent()
        .ok_or_else(|| "Некорректный путь сохранения".to_string())?;
    let tmp_name = format!(
        ".{}.tmp",
        target
            .file_name()
            .map(|n| n.to_string_lossy())
            .unwrap_or_default()
    );
    let tmp_path = parent.join(tmp_name);

    fs::write(&tmp_path, bytes).map_err(|e| format!("Ошибка записи временного файла: {e}"))?;
    fs::rename(&tmp_path, target).map_err(|e| {
        let _ = fs::remove_file(&tmp_path);
        format!("Ошибка атомарного сохранения файла: {e}")
    })?;
    Ok(())
}

pub fn list_workspace_files(dir: &Path) -> Result<Vec<WorkspaceFileMeta>, String> {
    let entries = fs::read_dir(dir)
        .map_err(|e| format!("Не удалось прочитать папку OmniOffice: {e}"))?;
    let mut files = Vec::new();

    for entry in entries.flatten() {
        let path = entry.path();
        if !path.is_file() {
            continue;
        }
        let name = entry.file_name().to_string_lossy().to_string();
        if name.starts_with('.') {
            continue;
        }
        let meta = match entry.metadata() {
            Ok(m) => m,
            Err(_) => continue,
        };
        let modified_ms = meta
            .modified()
            .ok()
            .and_then(|t| t.duration_since(UNIX_EPOCH).ok())
            .map(|d| d.as_millis() as u64)
            .unwrap_or(0);
        let extension = path
            .extension()
            .map(|e| e.to_string_lossy().to_lowercase())
            .unwrap_or_default();

        files.push(WorkspaceFileMeta {
            name,
            path: path.to_string_lossy().to_string(),
            size_bytes: meta.len(),
            modified_ms,
            extension,
        });
    }

    files.sort_by(|a, b| b.modified_ms.cmp(&a.modified_ms));
    Ok(files)
}
