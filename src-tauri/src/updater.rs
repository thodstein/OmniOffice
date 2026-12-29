use serde::Serialize;

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct AppUpdateMeta {
    pub current_version: String,
    pub platform: String,
    pub arch: String,
    pub preferred_asset_ext: String,
    pub updater_ready: bool,
}

/// Returns current native OmniOffice version and platform target so the frontend
/// auto-updater can match the right GitHub Release asset (.exe/.msi or .apk).
#[tauri::command]
pub fn get_app_update_meta_native() -> AppUpdateMeta {
    let os = std::env::consts::OS;
    let preferred_ext = match os {
        "windows" => ".exe",
        "android" => ".apk",
        _ => ".zip",
    };

    AppUpdateMeta {
        current_version: env!("CARGO_PKG_VERSION").to_string(),
        platform: os.to_string(),
        arch: std::env::consts::ARCH.to_string(),
        preferred_asset_ext: preferred_ext.to_string(),
        updater_ready: true,
    }
}
