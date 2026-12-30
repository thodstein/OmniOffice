mod ai_local;
mod openxml;
mod pptx_native;
mod storage;
mod updater;
mod vault;
mod workspace_bundle;
mod xlsx_native;

use ai_local::LocalAiEngineStatus;
use pptx_native::NativeSlidePayload;
use serde::Serialize;
use std::fs;
use std::path::PathBuf;
use storage::{
    atomic_write_bytes, list_workspace_files, resolve_workspace_dir, sanitize_filename,
    WorkspaceFileMeta,
};
use tauri::AppHandle;
use workspace_bundle::{FileIntegrityEntry, WorkspaceStats};
use xlsx_native::NativeSheetPayload;

#[cfg(not(any(target_os = "android", target_os = "ios")))]
use tauri::{Emitter, Manager};

const SUPPORTED_EXTS: &[&str] = &["docx", "xlsx", "xls", "ods", "pptx", "csv", "omnioffice", "json"];

fn is_supported_office_path(raw: &str) -> bool {
    let p = PathBuf::from(raw);
    if !p.is_file() {
        return false;
    }
    p.extension()
        .and_then(|e| e.to_str())
        .map(|ext| SUPPORTED_EXTS.contains(&ext.to_ascii_lowercase().as_str()))
        .unwrap_or(false)
}

fn find_first_office_arg(args: &[String]) -> Option<String> {
    args.iter()
        .skip(1)
        .find(|arg| !arg.starts_with('-') && is_supported_office_path(arg))
        .cloned()
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct NativeRuntimeInfo {
    pub platform: String,
    pub arch: String,
    pub engine: String,
    pub workspace_dir: String,
    pub google_dependency: bool,
}

#[tauri::command]
fn get_native_runtime_info(app: AppHandle) -> Result<NativeRuntimeInfo, String> {
    let dir = resolve_workspace_dir(&app)?;
    Ok(NativeRuntimeInfo {
        platform: std::env::consts::OS.to_string(),
        arch: std::env::consts::ARCH.to_string(),
        engine: "Rust + Tauri v2 (calamine + rust_xlsxwriter + OpenXML + File Associations + Local AI)".to_string(),
        workspace_dir: dir.to_string_lossy().to_string(),
        google_dependency: false,
    })
}

#[tauri::command]
fn get_launch_file_path_native() -> Option<String> {
    let args: Vec<String> = std::env::args().collect();
    find_first_office_arg(&args)
}

#[tauri::command]
fn read_document_from_path_native(full_path: String) -> Result<Vec<u8>, String> {
    if !is_supported_office_path(&full_path) {
        return Err("Неподдерживаемый тип файла или файл не найден.".to_string());
    }
    fs::read(&full_path).map_err(|e| format!("Не удалось прочитать файл «{full_path}»: {e}"))
}

#[tauri::command]
fn save_document_to_path_native(full_path: String, bytes: Vec<u8>) -> Result<String, String> {
    let target = PathBuf::from(&full_path);
    let ext_ok = target
        .extension()
        .and_then(|e| e.to_str())
        .map(|ext| SUPPORTED_EXTS.contains(&ext.to_ascii_lowercase().as_str()) || ext.eq_ignore_ascii_case("pdf") || ext.eq_ignore_ascii_case("html"))
        .unwrap_or(false);
    if !ext_ok {
        return Err("Разрешено сохранение только офисных форматов (.docx, .xlsx, .pptx, .pdf, .html, .csv, .omnioffice).".to_string());
    }
    atomic_write_bytes(&target, &bytes)?;
    Ok(target.to_string_lossy().to_string())
}

#[tauri::command]
fn list_workspace_documents(app: AppHandle) -> Result<Vec<WorkspaceFileMeta>, String> {
    let dir = resolve_workspace_dir(&app)?;
    list_workspace_files(&dir)
}

#[tauri::command]
fn save_document_native(app: AppHandle, file_name: String, bytes: Vec<u8>) -> Result<String, String> {
    let safe = sanitize_filename(&file_name)?;
    let dir = resolve_workspace_dir(&app)?;
    let target = dir.join(&safe);
    atomic_write_bytes(&target, &bytes)?;
    Ok(target.to_string_lossy().to_string())
}

#[tauri::command]
fn open_document_native(app: AppHandle, file_name: String) -> Result<Vec<u8>, String> {
    let safe = sanitize_filename(&file_name)?;
    let dir = resolve_workspace_dir(&app)?;
    let target = dir.join(&safe);
    fs::read(&target).map_err(|e| format!("Не удалось открыть файл «{safe}»: {e}"))
}

#[tauri::command]
fn delete_document_native(app: AppHandle, file_name: String) -> Result<(), String> {
    let safe = sanitize_filename(&file_name)?;
    let dir = resolve_workspace_dir(&app)?;
    let target = dir.join(&safe);
    if target.exists() {
        fs::remove_file(&target).map_err(|e| format!("Не удалось удалить файл «{safe}»: {e}"))?;
    }
    Ok(())
}

#[tauri::command]
fn parse_docx_native(bytes: Vec<u8>) -> Result<String, String> {
    openxml::extract_docx_text(&bytes)
}

#[tauri::command]
fn build_docx_native(title: String, body_text: String) -> Result<Vec<u8>, String> {
    openxml::build_docx_bytes(&title, &body_text)
}

#[tauri::command]
fn parse_xlsx_native(bytes: Vec<u8>) -> Result<Vec<NativeSheetPayload>, String> {
    xlsx_native::parse_xlsx_bytes(&bytes)
}

#[tauri::command]
fn build_xlsx_native(sheets: Vec<NativeSheetPayload>) -> Result<Vec<u8>, String> {
    xlsx_native::build_xlsx_bytes(&sheets)
}

#[tauri::command]
fn parse_pptx_native(bytes: Vec<u8>) -> Result<Vec<NativeSlidePayload>, String> {
    pptx_native::parse_pptx_bytes(&bytes)
}

#[tauri::command]
fn build_pptx_native(slides: Vec<NativeSlidePayload>) -> Result<Vec<u8>, String> {
    pptx_native::build_pptx_bytes(&slides)
}

#[tauri::command]
fn inspect_workspace_stats_native(app: AppHandle) -> Result<WorkspaceStats, String> {
    let dir = resolve_workspace_dir(&app)?;
    workspace_bundle::inspect_workspace_stats(&dir)
}

#[tauri::command]
fn export_workspace_zip_native(app: AppHandle) -> Result<Vec<u8>, String> {
    let dir = resolve_workspace_dir(&app)?;
    workspace_bundle::export_workspace_bundle_zip(&dir)
}

#[tauri::command]
fn create_backup_snapshot_native(app: AppHandle) -> Result<String, String> {
    let dir = resolve_workspace_dir(&app)?;
    workspace_bundle::create_backup_snapshot(&dir)
}

#[tauri::command]
fn verify_workspace_integrity_native(app: AppHandle) -> Result<Vec<FileIntegrityEntry>, String> {
    let dir = resolve_workspace_dir(&app)?;
    workspace_bundle::verify_workspace_integrity(&dir)
}

#[tauri::command]
fn detect_local_ai_engines() -> Vec<LocalAiEngineStatus> {
    ai_local::detect_local_ai_engines()
}

#[tauri::command]
fn invoke_local_ai_native(
    endpoint: String,
    model: String,
    system_prompt: String,
    user_prompt: String,
) -> Result<String, String> {
    ai_local::invoke_local_ai(&endpoint, &model, &system_prompt, &user_prompt)
}

#[tauri::command]
fn launch_windows_copilot_native() -> Result<String, String> {
    ai_local::launch_windows_copilot()
}

#[tauri::command]
fn get_system_hardware_info_native() -> ai_local::SystemHardwareInfo {
    ai_local::get_system_hardware_info()
}

#[cfg_attr(mobile, tauri::mobile_entry_point)]
pub fn run() {
    let builder = tauri::Builder::default()
        .plugin(tauri_plugin_dialog::init())
        .plugin(tauri_plugin_fs::init());

    #[cfg(not(any(target_os = "android", target_os = "ios")))]
    let builder = builder
        .plugin(tauri_plugin_updater::Builder::new().build())
        .plugin(tauri_plugin_process::init())
        .plugin(tauri_plugin_single_instance::init(|app, args, _cwd| {
            if let Some(window) = app.get_webview_window("main") {
                let _ = window.unminimize();
                let _ = window.set_focus();
            }
            if let Some(file_path) = find_first_office_arg(&args) {
                let _ = app.emit("omnioffice://open-file", file_path);
            }
        }))
        .plugin(
            tauri_plugin_global_shortcut::Builder::new()
                .with_handler(|app, _shortcut, event| {
                    if matches!(event.state, tauri_plugin_global_shortcut::ShortcutState::Pressed) {
                        if let Some(window) = app.get_webview_window("main") {
                            let _ = window.unminimize();
                            let _ = window.set_focus();
                        }
                        let _ = app.emit("omnioffice://toggle-voice", true);
                    }
                })
                .build(),
        )
        .setup(|app| {
            use tauri_plugin_global_shortcut::GlobalShortcutExt;
            let _ = app.global_shortcut().register("Alt+Shift+V");
            Ok(())
        });

    builder
        .invoke_handler(tauri::generate_handler![
            get_native_runtime_info,
            get_launch_file_path_native,
            read_document_from_path_native,
            save_document_to_path_native,
            list_workspace_documents,
            save_document_native,
            open_document_native,
            delete_document_native,
            parse_docx_native,
            build_docx_native,
            parse_xlsx_native,
            build_xlsx_native,
            parse_pptx_native,
            build_pptx_native,
            inspect_workspace_stats_native,
            export_workspace_zip_native,
            create_backup_snapshot_native,
            verify_workspace_integrity_native,
            detect_local_ai_engines,
            invoke_local_ai_native,
            launch_windows_copilot_native,
            get_system_hardware_info_native,
            updater::get_app_update_meta_native,
            updater::verify_sha256_native,
            vault::encrypt_vault_blob_native,
            vault::decrypt_vault_blob_native,
        ])
        .run(tauri::generate_context!())
        .expect("Ошибка запуска нативного ядра OmniOffice");
}
