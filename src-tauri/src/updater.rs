use serde::Serialize;
use sha2::{Digest, Sha256};

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct AppUpdateMeta {
    pub current_version: String,
    pub platform: String,
    pub arch: String,
    pub preferred_asset_ext: String,
    pub updater_ready: bool,
    pub supports_silent_install: bool,
    pub supports_android_in_app_apk: bool,
}

/// Returns current native OmniOffice version and platform target so the frontend
/// auto-updater can run silent in-place Windows updates or in-app Android APK updates.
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
        supports_silent_install: cfg!(not(any(target_os = "android", target_os = "ios"))),
        supports_android_in_app_apk: cfg!(target_os = "android"),
    }
}

/// Computes and verifies a lowercase hex SHA-256 digest of downloaded installer/APK bytes.
#[tauri::command]
pub fn verify_sha256_native(bytes: Vec<u8>, expected_hex: String) -> bool {
    let mut hasher = Sha256::new();
    hasher.update(&bytes);
    let digest = hasher.finalize();
    let mut actual_hex = String::with_capacity(64);
    for b in digest {
        use std::fmt::Write;
        let _ = write!(&mut actual_hex, "{b:02x}");
    }
    actual_hex.eq_ignore_ascii_case(expected_hex.trim())
}
