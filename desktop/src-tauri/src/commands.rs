use crate::errors::AppError;
use crate::kisordoc::{
    self, ExcelCleanApplyRequest, ExcelCleanPreviewRequest, KisorGenerateRequest, KisorJobCreated,
    KisorOption, KisorPackage, KisorProjectConfig, KisorRepeatMembersResponse, KisorTemplate,
    MscPushExcelRequest,
};
use crate::models::AppConfig;
use crate::state::AppState;
use std::path::PathBuf;
use tauri::State;

#[tauri::command]
pub async fn kisor_health(state: State<'_, AppState>) -> Result<serde_json::Value, AppError> {
    let url = state.get_config().kisor_api_url;
    kisordoc::health_check(&state.http_client, &url).await
}

#[tauri::command]
pub async fn kisor_health_with_url(
    url: String,
    state: State<'_, AppState>,
) -> Result<serde_json::Value, AppError> {
    kisordoc::health_check(&state.http_client, &url).await
}

#[tauri::command]
pub async fn kisor_get_options(state: State<'_, AppState>) -> Result<Vec<KisorOption>, AppError> {
    let url = state.get_config().kisor_api_url;
    kisordoc::get_options(&state.http_client, &url).await
}

#[tauri::command]
pub async fn kisor_get_packages(
    option: String,
    state: State<'_, AppState>,
) -> Result<Vec<KisorPackage>, AppError> {
    let url = state.get_config().kisor_api_url;
    kisordoc::get_packages(&state.http_client, &url, &option).await
}

#[tauri::command]
pub async fn kisor_get_templates(
    option: String,
    state: State<'_, AppState>,
) -> Result<Vec<KisorTemplate>, AppError> {
    let url = state.get_config().kisor_api_url;
    kisordoc::get_templates(&state.http_client, &url, &option).await
}

#[tauri::command]
pub async fn kisor_get_repeat_members(
    option: String,
    package_label: String,
    group: Option<String>,
    state: State<'_, AppState>,
) -> Result<KisorRepeatMembersResponse, AppError> {
    let url = state.get_config().kisor_api_url;
    kisordoc::get_repeat_members(
        &state.http_client,
        &url,
        &option,
        &package_label,
        group.as_deref().unwrap_or(""),
    )
    .await
}

#[tauri::command]
pub async fn kisor_generate(
    request: KisorGenerateRequest,
    state: State<'_, AppState>,
) -> Result<KisorJobCreated, AppError> {
    let url = state.get_config().kisor_api_url;
    kisordoc::create_generate_job(&state.http_client, &url, &request).await
}

#[tauri::command]
pub async fn kisor_validate_placeholders(
    request: KisorGenerateRequest,
    state: State<'_, AppState>,
) -> Result<serde_json::Value, AppError> {
    let url = state.get_config().kisor_api_url;
    kisordoc::validate_placeholders(&state.http_client, &url, &request).await
}

#[tauri::command]
pub async fn kisor_get_job(
    job_id: String,
    log_offset: Option<usize>,
    state: State<'_, AppState>,
) -> Result<serde_json::Value, AppError> {
    let url = state.get_config().kisor_api_url;
    kisordoc::get_job_status(&state.http_client, &url, &job_id, log_offset.unwrap_or(0)).await
}

#[tauri::command]
pub async fn kisor_list_jobs(
    limit: Option<usize>,
    state: State<'_, AppState>,
) -> Result<serde_json::Value, AppError> {
    let url = state.get_config().kisor_api_url;
    kisordoc::list_jobs(&state.http_client, &url, limit.unwrap_or(20)).await
}

#[tauri::command]
pub async fn kisor_delete_job(
    job_id: String,
    state: State<'_, AppState>,
) -> Result<serde_json::Value, AppError> {
    let url = state.get_config().kisor_api_url;
    kisordoc::delete_job(&state.http_client, &url, &job_id).await
}

#[tauri::command]
pub async fn kisor_cancel_job(
    job_id: String,
    state: State<'_, AppState>,
) -> Result<serde_json::Value, AppError> {
    let url = state.get_config().kisor_api_url;
    kisordoc::cancel_job(&state.http_client, &url, &job_id).await
}

#[tauri::command]
pub async fn kisor_get_project_config(
    state: State<'_, AppState>,
) -> Result<KisorProjectConfig, AppError> {
    let url = state.get_config().kisor_api_url;
    kisordoc::get_project_config(&state.http_client, &url).await
}

#[tauri::command]
pub async fn kisor_save_project_config(
    config: KisorProjectConfig,
    state: State<'_, AppState>,
) -> Result<KisorProjectConfig, AppError> {
    let url = state.get_config().kisor_api_url;
    kisordoc::save_project_config(&state.http_client, &url, &config).await
}

#[tauri::command]
pub async fn kisor_msc_lookup(
    code: String,
    state: State<'_, AppState>,
) -> Result<serde_json::Value, AppError> {
    let url = state.get_config().kisor_api_url;
    kisordoc::msc_lookup(&state.http_client, &url, &code).await
}

#[tauri::command]
pub async fn kisor_msc_excel_targets(
    state: State<'_, AppState>,
) -> Result<serde_json::Value, AppError> {
    let url = state.get_config().kisor_api_url;
    kisordoc::msc_excel_targets(&state.http_client, &url).await
}

#[tauri::command]
pub async fn kisor_msc_push_to_excel(
    request: MscPushExcelRequest,
    state: State<'_, AppState>,
) -> Result<serde_json::Value, AppError> {
    let url = state.get_config().kisor_api_url;
    kisordoc::msc_push_to_excel(&state.http_client, &url, &request).await
}

#[tauri::command]
pub async fn kisor_list_checkpoints(
    state: State<'_, AppState>,
) -> Result<serde_json::Value, AppError> {
    let url = state.get_config().kisor_api_url;
    kisordoc::list_checkpoints(&state.http_client, &url).await
}

#[tauri::command]
pub async fn kisor_undo_checkpoint(
    checkpoint_id: String,
    force: Option<bool>,
    state: State<'_, AppState>,
) -> Result<serde_json::Value, AppError> {
    let url = state.get_config().kisor_api_url;
    kisordoc::undo_checkpoint(&state.http_client, &url, &checkpoint_id, force.unwrap_or(false)).await
}

#[tauri::command]
pub async fn kisor_delete_checkpoint(
    checkpoint_id: String,
    state: State<'_, AppState>,
) -> Result<serde_json::Value, AppError> {
    let url = state.get_config().kisor_api_url;
    kisordoc::delete_checkpoint(&state.http_client, &url, &checkpoint_id).await
}

#[tauri::command]
pub async fn kisor_clear_checkpoints(
    state: State<'_, AppState>,
) -> Result<serde_json::Value, AppError> {
    let url = state.get_config().kisor_api_url;
    kisordoc::clear_checkpoints(&state.http_client, &url).await
}

#[tauri::command]
pub async fn kisor_excel_clean_preview(
    request: ExcelCleanPreviewRequest,
    state: State<'_, AppState>,
) -> Result<serde_json::Value, AppError> {
    let url = state.get_config().kisor_api_url;
    kisordoc::excel_clean_preview(&state.http_client, &url, &request).await
}

#[tauri::command]
pub async fn kisor_excel_clean_apply(
    request: ExcelCleanApplyRequest,
    state: State<'_, AppState>,
) -> Result<serde_json::Value, AppError> {
    let url = state.get_config().kisor_api_url;
    kisordoc::excel_clean_apply(&state.http_client, &url, &request).await
}

#[tauri::command]
pub async fn kisor_download_job_zip(
    job_id: String,
    dest_path: Option<String>,
    state: State<'_, AppState>,
) -> Result<String, AppError> {
    let cfg = state.get_config();
    let out_dir = if cfg.output_dir.trim().is_empty() {
        AppConfig::default().output_dir
    } else {
        cfg.output_dir
    };
    let target = match dest_path {
        Some(p) if !p.trim().is_empty() => PathBuf::from(p),
        _ => PathBuf::from(&out_dir)
            .join(format!("kisordoc_{}.zip", &job_id[..job_id.len().min(8)])),
    };
    kisordoc::download_job_zip(&state.http_client, &cfg.kisor_api_url, &job_id, &target).await
}

#[tauri::command]
pub fn open_folder(path: String) -> Result<(), AppError> {
    let p = PathBuf::from(&path);
    let target = if p.is_file() {
        p.parent().unwrap_or(&p).to_path_buf()
    } else {
        p
    };
    opener::open(&target).map_err(|e| AppError::Other(format!("Không mở được thư mục: {}", e)))
}

#[tauri::command]
pub fn open_file(path: String) -> Result<(), AppError> {
    let p = PathBuf::from(&path);
    if !p.is_file() {
        return Err(AppError::NotFound(format!("Không tìm thấy file: {}", path)));
    }
    opener::open(&p).map_err(|e| AppError::Other(format!("Không mở được file: {}", e)))
}

#[tauri::command]
pub fn get_settings(state: State<'_, AppState>) -> Result<AppConfig, AppError> {
    Ok(state.get_config())
}

#[tauri::command]
pub fn save_settings(config: AppConfig, state: State<'_, AppState>) -> Result<(), AppError> {
    state.save_config(&config)
}
