use crate::ai_vault;
use crate::errors::AppError;
use crate::kisordoc::{
    self, AiAuditPackageApiRequest, AiExtractPreviewApiRequest, AiTemplateApplyPatchApiRequest,
    AiTemplateConvertPreviewApiRequest, AiTemplateConvertSaveApiRequest,
    AiTemplateDiagnoseApiRequest, AiTemplatePatchItem, AiTestRequest, DocxNd30ApplyApiRequest,
    DocxSpellcheckApiRequest, ExcelCleanApplyRequest, ExcelCleanPreviewRequest,
    HsmtExtractBatchApiRequest, HsmtParseApiRequest, HsmtPrepareApiRequest,
    KisorGenerateRequest, KisorJobCreated, KisorOption, KisorPackage, KisorProjectConfig,
    KisorRepeatMembersResponse, KisorTemplate, MscPushExcelRequest,
};
use crate::models::{AiConfigView, AiSaveConfigPayload, AiTestConnectionPayload, AppConfig};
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
    // Giữ nguyên cấu hình AI hiện tại khi người dùng lưu từ thẻ Kết nối / Giao diện
    let current = state.get_config();
    let merged = AppConfig {
        kisor_api_url: config.kisor_api_url,
        output_dir: config.output_dir,
        theme: config.theme,
        ai_provider: current.ai_provider,
        ai_base_url: current.ai_base_url,
        ai_model: current.ai_model,
        ai_confirm_before_write: current.ai_confirm_before_write,
        ai_max_file_mb: current.ai_max_file_mb,
        ai_max_pdf_pages: current.ai_max_pdf_pages,
    };
    state.save_config(&merged)
}

fn build_ai_config_view(state: &AppState) -> AiConfigView {
    let cfg = state.get_config();
    let vault_path = state.vault_path();
    AiConfigView {
        has_api_key: ai_vault::has_api_key(&vault_path, &cfg.ai_provider),
        saved_providers: ai_vault::list_saved_providers(&vault_path),
        ai_provider: cfg.ai_provider,
        ai_base_url: cfg.ai_base_url,
        ai_model: cfg.ai_model,
        ai_confirm_before_write: cfg.ai_confirm_before_write,
        ai_max_file_mb: cfg.ai_max_file_mb,
        ai_max_pdf_pages: cfg.ai_max_pdf_pages,
    }
}

#[tauri::command]
pub fn ai_get_config(state: State<'_, AppState>) -> Result<AiConfigView, AppError> {
    Ok(build_ai_config_view(&state))
}

#[tauri::command]
pub fn ai_save_config(
    payload: AiSaveConfigPayload,
    state: State<'_, AppState>,
) -> Result<AiConfigView, AppError> {
    let provider = payload.ai_provider.trim().to_lowercase();
    if provider.is_empty() {
        return Err(AppError::Validation("Nhà cung cấp AI không hợp lệ.".to_string()));
    }
    if let Some(raw_key) = payload.api_key.as_deref() {
        let trimmed = raw_key.trim();
        if !trimmed.is_empty() {
            ai_vault::save_api_key(&state.vault_path(), &provider, trimmed)?;
        }
    }

    let mut cfg = state.get_config();
    cfg.ai_provider = provider;
    cfg.ai_base_url = payload.ai_base_url.trim().to_string();
    cfg.ai_model = payload.ai_model.trim().to_string();
    cfg.ai_confirm_before_write = payload.ai_confirm_before_write;
    cfg.ai_max_file_mb = payload.ai_max_file_mb.clamp(1, 100);
    cfg.ai_max_pdf_pages = payload.ai_max_pdf_pages.clamp(1, 200);
    state.save_config(&cfg)?;

    Ok(build_ai_config_view(&state))
}

#[tauri::command]
pub fn ai_clear_api_key(
    provider: Option<String>,
    state: State<'_, AppState>,
) -> Result<AiConfigView, AppError> {
    ai_vault::clear_api_key(&state.vault_path(), provider.as_deref())?;
    Ok(build_ai_config_view(&state))
}

#[tauri::command]
pub async fn ai_test_connection(
    payload: AiTestConnectionPayload,
    state: State<'_, AppState>,
) -> Result<serde_json::Value, AppError> {
    let cfg = state.get_config();
    let provider = payload.ai_provider.trim().to_lowercase();
    let draft_key = payload
        .api_key
        .as_deref()
        .map(|s| s.trim().to_string())
        .filter(|s| !s.is_empty());

    let resolved_key = match draft_key {
        Some(k) => Some(k),
        None => ai_vault::get_api_key(&state.vault_path(), &provider)?,
    };

    let req = AiTestRequest {
        provider,
        base_url: payload.ai_base_url.trim().to_string(),
        model: payload.ai_model.trim().to_string(),
    };
    kisordoc::ai_test_connection(
        &state.http_client,
        &cfg.kisor_api_url,
        &req,
        resolved_key.as_deref(),
    )
    .await
}

#[tauri::command]
pub async fn ai_list_models(
    payload: AiTestConnectionPayload,
    state: State<'_, AppState>,
) -> Result<serde_json::Value, AppError> {
    let cfg = state.get_config();
    let provider = payload.ai_provider.trim().to_lowercase();
    let draft_key = payload
        .api_key
        .as_deref()
        .map(|s| s.trim().to_string())
        .filter(|s| !s.is_empty());

    let resolved_key = match draft_key {
        Some(k) => Some(k),
        None => ai_vault::get_api_key(&state.vault_path(), &provider)?,
    };

    let req = AiTestRequest {
        provider,
        base_url: payload.ai_base_url.trim().to_string(),
        model: String::new(),
    };
    kisordoc::ai_list_models(
        &state.http_client,
        &cfg.kisor_api_url,
        &req,
        resolved_key.as_deref(),
    )
    .await
}

#[tauri::command]
pub async fn ai_ocr_status(state: State<'_, AppState>) -> Result<serde_json::Value, AppError> {
    let cfg = state.get_config();
    kisordoc::ai_ocr_status(&state.http_client, &cfg.kisor_api_url).await
}

#[tauri::command]
pub async fn ai_extract_to_excel_preview(
    file_path: String,
    target_filename: String,
    target_sheet: String,
    extract_mode: Option<String>,
    state: State<'_, AppState>,
) -> Result<serde_json::Value, AppError> {
    let cfg = state.get_config();
    let provider = cfg.ai_provider.trim().to_lowercase();
    let resolved_key = ai_vault::get_api_key(&state.vault_path(), &provider)?;

    let req = AiExtractPreviewApiRequest {
        file_path,
        target_filename,
        target_sheet,
        provider,
        base_url: cfg.ai_base_url,
        model: cfg.ai_model,
        extract_mode: extract_mode.unwrap_or_else(|| "auto".to_string()),
        max_file_mb: cfg.ai_max_file_mb,
        max_pdf_pages: cfg.ai_max_pdf_pages,
    };
    kisordoc::ai_extract_preview(
        &state.http_client,
        &cfg.kisor_api_url,
        &req,
        resolved_key.as_deref(),
    )
    .await
}

#[tauri::command]
pub async fn ai_audit_package(
    option: String,
    package_label: String,
    include_ai: Option<bool>,
    repeat_member: Option<String>,
    repeat_members: Option<Vec<String>>,
    state: State<'_, AppState>,
) -> Result<serde_json::Value, AppError> {
    let cfg = state.get_config();
    let provider = cfg.ai_provider.trim().to_lowercase();
    let use_ai = include_ai.unwrap_or(true);
    let resolved_key = if use_ai {
        ai_vault::get_api_key(&state.vault_path(), &provider)?
    } else {
        None
    };

    let req = AiAuditPackageApiRequest {
        option,
        package_label,
        provider,
        base_url: cfg.ai_base_url,
        model: cfg.ai_model,
        include_ai: use_ai,
        repeat_member: repeat_member.unwrap_or_default(),
        repeat_members: repeat_members.unwrap_or_default(),
    };
    kisordoc::ai_audit_package(
        &state.http_client,
        &cfg.kisor_api_url,
        &req,
        resolved_key.as_deref(),
    )
    .await
}

#[tauri::command]
pub async fn ai_template_diagnose(
    option: Option<String>,
    template_name: Option<String>,
    template_path: Option<String>,
    error_message: Option<String>,
    missing_vars: Option<Vec<String>>,
    state: State<'_, AppState>,
) -> Result<serde_json::Value, AppError> {
    let cfg = state.get_config();
    let provider = cfg.ai_provider.trim().to_lowercase();
    let resolved_key = ai_vault::get_api_key(&state.vault_path(), &provider)?;

    let req = AiTemplateDiagnoseApiRequest {
        option: option.unwrap_or_default(),
        template_name: template_name.unwrap_or_default(),
        template_path: template_path.unwrap_or_default(),
        error_message: error_message.unwrap_or_default(),
        missing_vars: missing_vars.unwrap_or_default(),
        schema_only: true,
        provider,
        base_url: cfg.ai_base_url,
        model: cfg.ai_model,
        max_file_mb: cfg.ai_max_file_mb,
    };
    kisordoc::ai_template_diagnose(
        &state.http_client,
        &cfg.kisor_api_url,
        &req,
        resolved_key.as_deref(),
    )
    .await
}

#[tauri::command]
pub async fn ai_template_apply_patch(
    option: Option<String>,
    template_name: Option<String>,
    template_path: Option<String>,
    patches: Vec<AiTemplatePatchItem>,
    expected_sha256: Option<String>,
    require_valid_syntax: Option<bool>,
    state: State<'_, AppState>,
) -> Result<serde_json::Value, AppError> {
    let cfg = state.get_config();
    let req = AiTemplateApplyPatchApiRequest {
        option: option.unwrap_or_default(),
        template_name: template_name.unwrap_or_default(),
        template_path: template_path.unwrap_or_default(),
        patches,
        expected_sha256: expected_sha256.unwrap_or_default(),
        require_valid_syntax: require_valid_syntax.unwrap_or(true),
    };
    kisordoc::ai_template_apply_patch(&state.http_client, &cfg.kisor_api_url, &req).await
}

#[tauri::command]
pub async fn ai_template_convert_preview(
    source_docx_path: String,
    option: Option<String>,
    state: State<'_, AppState>,
) -> Result<serde_json::Value, AppError> {
    let cfg = state.get_config();
    let provider = cfg.ai_provider.trim().to_lowercase();
    let resolved_key = ai_vault::get_api_key(&state.vault_path(), &provider)?;

    let req = AiTemplateConvertPreviewApiRequest {
        source_docx_path,
        option: option.unwrap_or_default(),
        provider,
        base_url: cfg.ai_base_url,
        model: cfg.ai_model,
        max_file_mb: cfg.ai_max_file_mb,
    };
    kisordoc::ai_template_convert_preview(
        &state.http_client,
        &cfg.kisor_api_url,
        &req,
        resolved_key.as_deref(),
    )
    .await
}

#[tauri::command]
pub async fn ai_template_convert_save(
    source_docx_path: String,
    output_docx_path: String,
    replacements: Vec<AiTemplatePatchItem>,
    overwrite: Option<bool>,
    expected_source_sha256: Option<String>,
    require_valid_syntax: Option<bool>,
    state: State<'_, AppState>,
) -> Result<serde_json::Value, AppError> {
    let cfg = state.get_config();
    let req = AiTemplateConvertSaveApiRequest {
        source_docx_path,
        output_docx_path,
        replacements,
        overwrite: overwrite.unwrap_or(false),
        expected_source_sha256: expected_source_sha256.unwrap_or_default(),
        require_valid_syntax: require_valid_syntax.unwrap_or(true),
    };
    kisordoc::ai_template_convert_save(&state.http_client, &cfg.kisor_api_url, &req).await
}

#[tauri::command]
pub async fn docx_nd30_preview(
    docx_path: String,
    state: State<'_, AppState>,
) -> Result<serde_json::Value, AppError> {
    let cfg = state.get_config();
    kisordoc::docx_nd30_preview(&state.http_client, &cfg.kisor_api_url, &docx_path).await
}

#[tauri::command]
pub async fn docx_nd30_apply(
    docx_path: String,
    fix_margins_a4: bool,
    fix_font_tnr: bool,
    clean_whitespace: bool,
    expected_sha256: Option<String>,
    state: State<'_, AppState>,
) -> Result<serde_json::Value, AppError> {
    let cfg = state.get_config();
    let req = DocxNd30ApplyApiRequest {
        docx_path,
        fix_margins_a4,
        fix_font_tnr,
        clean_whitespace,
        expected_sha256: expected_sha256.unwrap_or_default(),
    };
    kisordoc::docx_nd30_apply(&state.http_client, &cfg.kisor_api_url, &req).await
}

#[tauri::command]
pub async fn docx_spellcheck(
    docx_path: String,
    include_ai: Option<bool>,
    state: State<'_, AppState>,
) -> Result<serde_json::Value, AppError> {
    let cfg = state.get_config();
    let provider = cfg.ai_provider.trim().to_lowercase();
    let use_ai = include_ai.unwrap_or(false);
    let resolved_key = if use_ai {
        ai_vault::get_api_key(&state.vault_path(), &provider)?
    } else {
        None
    };

    let req = DocxSpellcheckApiRequest {
        docx_path,
        include_ai: use_ai,
        provider,
        base_url: cfg.ai_base_url,
        model: cfg.ai_model,
        max_file_mb: cfg.ai_max_file_mb,
    };
    kisordoc::docx_spellcheck(
        &state.http_client,
        &cfg.kisor_api_url,
        &req,
        resolved_key.as_deref(),
    )
    .await
}

#[tauri::command]
pub async fn docx_spellcheck_exception(
    term: String,
    state: State<'_, AppState>,
) -> Result<serde_json::Value, AppError> {
    let cfg = state.get_config();
    kisordoc::docx_spellcheck_exception(&state.http_client, &cfg.kisor_api_url, &term).await
}

#[tauri::command]
pub async fn hsmt_parse(
    pkg_dir: String,
    lots: Option<Vec<String>>,
    ocr_fallback: Option<bool>,
    state: State<'_, AppState>,
) -> Result<serde_json::Value, AppError> {
    let cfg = state.get_config();
    let req = HsmtParseApiRequest {
        pkg_dir,
        lots,
        ocr_fallback: ocr_fallback.unwrap_or(true),
    };
    kisordoc::hsmt_parse(&state.http_client, &cfg.kisor_api_url, &req).await
}

#[tauri::command]
pub async fn hsmt_prepare(
    pkg_dir: String,
    ngan_sach: Option<u32>,
    state: State<'_, AppState>,
) -> Result<serde_json::Value, AppError> {
    let cfg = state.get_config();
    let req = HsmtPrepareApiRequest {
        pkg_dir,
        ngan_sach: ngan_sach.unwrap_or(30_000),
    };
    kisordoc::hsmt_prepare(&state.http_client, &cfg.kisor_api_url, &req).await
}

#[tauri::command]
pub async fn hsmt_extract_batch(
    pkg_dir: String,
    lo: String,
    max_retries: Option<u32>,
    force: Option<bool>,
    state: State<'_, AppState>,
) -> Result<serde_json::Value, AppError> {
    let cfg = state.get_config();
    let provider = cfg.ai_provider.trim().to_lowercase();
    let resolved_key = ai_vault::get_api_key(&state.vault_path(), &provider)?;

    let req = HsmtExtractBatchApiRequest {
        pkg_dir,
        lo,
        provider,
        base_url: cfg.ai_base_url,
        model: cfg.ai_model,
        max_retries: max_retries.unwrap_or(2),
        force: force.unwrap_or(false),
    };
    kisordoc::hsmt_extract_batch(
        &state.http_client,
        &cfg.kisor_api_url,
        &req,
        resolved_key.as_deref(),
    )
    .await
}

#[tauri::command]
pub async fn hsmt_check(
    pkg_dir: String,
    state: State<'_, AppState>,
) -> Result<serde_json::Value, AppError> {
    let cfg = state.get_config();
    kisordoc::hsmt_check(&state.http_client, &cfg.kisor_api_url, &pkg_dir).await
}

#[tauri::command]
pub async fn hsmt_get_result(
    pkg_dir: String,
    state: State<'_, AppState>,
) -> Result<serde_json::Value, AppError> {
    let cfg = state.get_config();
    kisordoc::hsmt_get_result(&state.http_client, &cfg.kisor_api_url, &pkg_dir).await
}

#[tauri::command]
pub async fn hsmt_excel_preview(
    pkg_dir: String,
    target_filename: String,
    target_sheet: String,
    state: State<'_, AppState>,
) -> Result<serde_json::Value, AppError> {
    let cfg = state.get_config();
    kisordoc::hsmt_excel_preview(
        &state.http_client,
        &cfg.kisor_api_url,
        &pkg_dir,
        &target_filename,
        &target_sheet,
    )
    .await
}
