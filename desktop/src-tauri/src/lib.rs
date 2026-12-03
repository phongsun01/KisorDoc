pub mod commands;
pub mod db;
pub mod errors;
pub mod executors;
pub mod kisordoc;
pub mod models;
pub mod paths;
pub mod secret_store;
pub mod state;

use commands::*;
use state::AppState;
use tauri::Manager;
use tracing_subscriber::{layer::SubscriberExt, util::SubscriberInitExt};

#[cfg_attr(mobile, tauri::mobile_entry_point)]
pub fn run() {
    let temp_dir = std::env::temp_dir();
    let log_path = temp_dir.join("kisordoc_desktop.log");
    let file_appender = tracing_appender::rolling::never(&temp_dir, "kisordoc_desktop.log");
    let (non_blocking, _guard) = tracing_appender::non_blocking(file_appender);

    let _ = tracing_subscriber::registry()
        .with(tracing_subscriber::EnvFilter::new("info,kisordoc_desktop=debug"))
        .with(tracing_subscriber::fmt::layer().with_writer(std::io::stdout))
        .with(tracing_subscriber::fmt::layer().with_writer(non_blocking))
        .try_init();

    tracing::info!("=== KisorDoc Studio starting (Log: {:?}) ===", log_path);

    tauri::Builder::default()
        .plugin(tauri_plugin_shell::init())
        .plugin(tauri_plugin_dialog::init())
        .plugin(tauri_plugin_single_instance::init(|_app, _args, _cwd| {}))
        .setup(move |app| {
            let app_data_dir = app
                .path()
                .app_local_data_dir()
                .unwrap_or_else(|_| temp_dir.join("KisorDocStudio"));
            let _ = std::fs::create_dir_all(&app_data_dir);
            let db_path = app_data_dir.join("kisordoc_studio.db");
            let db_path_str = db_path.to_string_lossy().to_string();
            tracing::info!("Persistent Database path: {}", db_path_str);

            let app_state = AppState::new(&db_path_str, app.handle().clone());
            app.manage(app_state);
            Ok(())
        })
        .invoke_handler(tauri::generate_handler![
            // KisorDoc API
            kisor_health,
            kisor_get_options,
            kisor_get_packages,
            kisor_get_templates,
            kisor_generate,
            kisor_get_job,
            kisor_list_jobs,
            kisor_delete_job,
            kisor_download_job_zip,
            open_folder,
            // Settings
            get_settings,
            save_settings,
            // Muse Session & Account & Proxy (giữ nguyên từ xitrum-AI-studio)
            check_muse_session,
            check_muse_session_by_cookie,
            list_provider_descriptors,
            list_accounts,
            save_account,
            delete_account,
            check_account_session,
            add_proxies,
            list_proxies,
            test_proxy,
            delete_proxy,
            delete_dead_proxies,
        ])
        .run(tauri::generate_context!())
        .expect("error while running tauri application");
}
