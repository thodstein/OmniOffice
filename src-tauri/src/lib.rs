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
use storage::{atomic_write_bytes, list_workspace_files, resolve_workspace_dir, sanitize_filename, WorkspaceFileMeta};
use tauri::AppHandle;
use workspace_bundle::{FileIntegrityEntry, WorkspaceStats};
use xlsx_native::NativeSheetPayload;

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
        engine: "Rust + Tauri v2 (Native WebView + OpenXML + Local AI / Windows Copilot)".to_string(),
        workspace_dir: dir.to_string_lossy().to_string(),
        google_dependency: false,
    })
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
        .plugin(tauri_plugin_process::init());

    builder
        .invoke_handler(tauri::generate_handler![
            get_native_runtime_info,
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
