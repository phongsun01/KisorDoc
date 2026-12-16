pub mod ai_vault;
pub mod commands;
pub mod errors;
pub mod kisordoc;
pub mod models;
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
            let config_path = app_data_dir.join("settings.json");

            let app_state = AppState::new(config_path);
            app.manage(app_state);
            Ok(())
        })
        .invoke_handler(tauri::generate_handler![
            kisor_health,
            kisor_health_with_url,
            kisor_get_options,
            kisor_get_packages,
            kisor_get_templates,
            kisor_get_repeat_members,
            kisor_generate,
            kisor_validate_placeholders,
            kisor_get_job,
            kisor_list_jobs,
            kisor_delete_job,
            kisor_cancel_job,
            kisor_get_project_config,
            kisor_save_project_config,
            kisor_msc_lookup,
            kisor_msc_excel_targets,
            kisor_msc_push_to_excel,
            kisor_list_checkpoints,
            kisor_undo_checkpoint,
            kisor_delete_checkpoint,
            kisor_clear_checkpoints,
            kisor_excel_clean_preview,
            kisor_excel_clean_apply,
            kisor_download_job_zip,
            open_folder,
            open_file,
            get_settings,
            save_settings,
            ai_get_config,
            ai_save_config,
            ai_clear_api_key,
            ai_test_connection,
            ai_list_models,
            ai_ocr_status,
            ai_extract_to_excel_preview,
            ai_audit_package,
            ai_template_diagnose,
            ai_template_apply_patch,
            ai_template_convert_preview,
            ai_template_convert_save,
            docx_nd30_preview,
            docx_nd30_apply,
            docx_spellcheck,
            docx_spellcheck_exception,
            hsmt_parse,
            hsmt_prepare,
            hsmt_extract_batch,
            hsmt_check,
            hsmt_get_result,
            hsmt_excel_preview,
        ])
        .run(tauri::generate_context!())
        .expect("error while running tauri application");
}
