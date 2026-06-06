// Prevents a console window from appearing in release builds on Windows
#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]

use std::fs;
use std::time::{SystemTime, UNIX_EPOCH};

/// Write the generated label HTML to a temp file and open it in the default
/// browser.  The HTML itself contains `window.print()` so the print dialog
/// opens automatically.  Edge / Chrome both respect the CSS @page size rule.
#[tauri::command]
fn print_labels(html: String) -> Result<(), String> {
    let ts = SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .map_err(|e| e.to_string())?
        .as_millis();

    let tmp_path = std::env::temp_dir().join(format!("st-labels-{}.html", ts));
    fs::write(&tmp_path, html).map_err(|e| e.to_string())?;

    let path_str = tmp_path.to_string_lossy().to_string();

    // `start ""` opens the file with Windows' default program association.
    // For .html files that's Edge (or Chrome/Firefox if configured).
    std::process::Command::new("cmd")
        .args(["/C", "start", "", &path_str])
        .spawn()
        .map_err(|e| e.to_string())?;

    Ok(())
}

fn main() {
    tauri::Builder::default()
        .invoke_handler(tauri::generate_handler![print_labels])
        .run(tauri::generate_context!())
        .expect("error while running tauri application");
}
