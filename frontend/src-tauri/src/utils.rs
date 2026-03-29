use tauri::{AppHandle, Manager};
use std::path::PathBuf;

pub fn format_timestamp(seconds: f64) -> String {
    let total_seconds = seconds as u64;
    let hours = total_seconds / 3600;
    let minutes = (total_seconds % 3600) / 60;
    let secs = total_seconds % 60;
    format!("{:02}:{:02}:{:02}", hours, minutes, secs)
}

/// Opens macOS System Settings to a specific privacy preference pane
#[cfg(target_os = "macos")]
#[tauri::command]
pub async fn open_system_settings(preference_pane: String) -> Result<(), String> {
    use std::process::Command;

    // Construct the URL for System Settings
    let url = format!("x-apple.systempreferences:com.apple.preference.security?{}", preference_pane);

    // Use the 'open' command on macOS to open the URL
    Command::new("open")
        .arg(&url)
        .spawn()
        .map_err(|e| format!("Failed to open system settings: {}", e))?;

    Ok(())
}

/// Resolves a path relative to the application's resource directory
/// (Handles cross-platform differences between Windows, macOS, and Linux)
pub fn resolve_resource_path(app: &AppHandle, sub_path: &str) -> Option<PathBuf> {
    match app.path().resource_dir() {
        Ok(resource_path) => {
            Some(resource_path.join(sub_path))
        }
        Err(e) => {
            log::error!("❌ [PathUtils] Failed to resolve resource directory: {}", e);
            None
        }
    }
}