use crate::errors::AppError;
use serde::{Deserialize, Serialize};
use std::path::Path;

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct KisorOption {
    pub key: String,
    pub label: String,
    #[serde(default)]
    pub r#type: String,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct KisorPackage {
    pub id: String,
    pub label: String,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct KisorTemplate {
    pub file: String,
    pub name: String,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct KisorGenerateRequest {
    pub option: String,
    pub package_label: String,
    pub templates: Vec<String>,
    pub config_row_range: Option<String>,
    #[serde(default)]
    pub group_name: Option<String>,
    pub dry_run: bool,
    #[serde(default)]
    pub preserve_output: bool,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct KisorRepeatMembersResponse {
    pub groups: Vec<String>,
    pub active_group: String,
    pub members: Vec<String>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct KisorJobCreated {
    pub job_id: String,
    pub status: String,
    pub poll_url: String,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct KisorProjectConfig {
    pub project_path: String,
    pub data_folder: String,
    pub template_folder: String,
    pub file_folder: String,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct MscPushExcelRequest {
    pub filename: String,
    pub sheet_name: String,
    pub fields: serde_json::Value,
    pub match_column: String,
    pub match_value: String,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct ExcelCleanPreviewRequest {
    pub filename: String,
    pub sheet_name: String,
    #[serde(default)]
    pub key_column: String,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct ExcelCleanApplyRequest {
    pub filename: String,
    pub sheet_name: String,
    #[serde(default)]
    pub key_column: String,
    pub selected_change_ids: Option<Vec<String>>,
    #[serde(default)]
    pub remove_empty_rows: bool,
    #[serde(default)]
    pub expected_sha256: String,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct AiTestRequest {
    pub provider: String,
    #[serde(default)]
    pub base_url: String,
    #[serde(default)]
    pub model: String,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct AiExtractPreviewApiRequest {
    pub file_path: String,
    pub target_filename: String,
    pub target_sheet: String,
    pub provider: String,
    #[serde(default)]
    pub base_url: String,
    #[serde(default)]
    pub model: String,
    #[serde(default)]
    pub extract_mode: String,
    pub max_file_mb: u32,
    pub max_pdf_pages: u32,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct AiAuditPackageApiRequest {
    pub option: String,
    pub package_label: String,
    pub provider: String,
    #[serde(default)]
    pub base_url: String,
    #[serde(default)]
    pub model: String,
    pub include_ai: bool,
    #[serde(default)]
    pub repeat_member: String,
    #[serde(default)]
    pub repeat_members: Vec<String>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct AiTemplatePatchItem {
    pub old_text: String,
    #[serde(default)]
    pub new_text: String,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct AiTemplateDiagnoseApiRequest {
    #[serde(default)]
    pub option: String,
    #[serde(default)]
    pub template_name: String,
    #[serde(default)]
    pub template_path: String,
    #[serde(default)]
    pub error_message: String,
    #[serde(default)]
    pub missing_vars: Vec<String>,
    pub schema_only: bool,
    pub provider: String,
    #[serde(default)]
    pub base_url: String,
    #[serde(default)]
    pub model: String,
    pub max_file_mb: u32,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct AiTemplateApplyPatchApiRequest {
    #[serde(default)]
    pub option: String,
    #[serde(default)]
    pub template_name: String,
    #[serde(default)]
    pub template_path: String,
    pub patches: Vec<AiTemplatePatchItem>,
    #[serde(default)]
    pub expected_sha256: String,
    pub require_valid_syntax: bool,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct AiTemplateConvertPreviewApiRequest {
    pub source_docx_path: String,
    #[serde(default)]
    pub option: String,
    pub provider: String,
    #[serde(default)]
    pub base_url: String,
    #[serde(default)]
    pub model: String,
    pub max_file_mb: u32,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct AiTemplateConvertSaveApiRequest {
    pub source_docx_path: String,
    pub output_docx_path: String,
    pub replacements: Vec<AiTemplatePatchItem>,
    #[serde(default)]
    pub overwrite: bool,
    #[serde(default)]
    pub expected_source_sha256: String,
    #[serde(default = "default_true")]
    pub require_valid_syntax: bool,
}

fn default_true() -> bool {
    true
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct DocxNd30ApplyApiRequest {
    pub docx_path: String,
    pub fix_margins_a4: bool,
    pub fix_font_tnr: bool,
    pub clean_whitespace: bool,
    #[serde(default)]
    pub expected_sha256: String,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct DocxSpellcheckApiRequest {
    pub docx_path: String,
    pub include_ai: bool,
    pub provider: String,
    #[serde(default)]
    pub base_url: String,
    #[serde(default)]
    pub model: String,
    pub max_file_mb: u32,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct HsmtParseApiRequest {
    pub pkg_dir: String,
    #[serde(default)]
    pub lots: Option<Vec<String>>,
    pub ocr_fallback: bool,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct HsmtPrepareApiRequest {
    pub pkg_dir: String,
    pub ngan_sach: u32,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct HsmtExtractBatchApiRequest {
    pub pkg_dir: String,
    pub lo: String,
    pub provider: String,
    #[serde(default)]
    pub base_url: String,
    #[serde(default)]
    pub model: String,
    pub max_retries: u32,
    pub force: bool,
}

fn base_url(api_url: &str) -> String {
    api_url.trim().trim_end_matches('/').to_string()
}

async fn handle_response<T: serde::de::DeserializeOwned>(
    resp: reqwest::Response,
) -> Result<T, AppError> {
    let status = resp.status();
    if !status.is_success() {
        let text = resp.text().await.unwrap_or_default();
        return Err(AppError::Other(format!(
            "KisorDoc API lỗi HTTP {}: {}",
            status.as_u16(),
            text
        )));
    }
    resp.json::<T>()
        .await
        .map_err(|e| AppError::Other(format!("Lỗi đọc JSON từ KisorDoc API: {}", e)))
}

pub async fn health_check(
    client: &reqwest::Client,
    api_url: &str,
) -> Result<serde_json::Value, AppError> {
    let url = format!("{}/", base_url(api_url));
    let resp = client
        .get(&url)
        .send()
        .await
        .map_err(|e| AppError::Other(format!("Không kết nối được KisorDoc API ({}): {}", url, e)))?;
    handle_response(resp).await
}

pub async fn get_options(
    client: &reqwest::Client,
    api_url: &str,
) -> Result<Vec<KisorOption>, AppError> {
    let url = format!("{}/options", base_url(api_url));
    let resp = client
        .get(&url)
        .send()
        .await
        .map_err(|e| AppError::Other(format!("Lỗi gọi /options: {}", e)))?;
    handle_response(resp).await
}

pub async fn get_packages(
    client: &reqwest::Client,
    api_url: &str,
    option: &str,
) -> Result<Vec<KisorPackage>, AppError> {
    let url = url::Url::parse_with_params(
        &format!("{}/packages", base_url(api_url)),
        &[("option", option)],
    )
    .map_err(|e| AppError::Other(format!("URL không hợp lệ: {}", e)))?;
    let resp = client
        .get(url)
        .send()
        .await
        .map_err(|e| AppError::Other(format!("Lỗi gọi /packages: {}", e)))?;
    handle_response(resp).await
}

pub async fn get_templates(
    client: &reqwest::Client,
    api_url: &str,
    option: &str,
) -> Result<Vec<KisorTemplate>, AppError> {
    let url = url::Url::parse_with_params(
        &format!("{}/templates", base_url(api_url)),
        &[("option", option)],
    )
    .map_err(|e| AppError::Other(format!("URL không hợp lệ: {}", e)))?;
    let resp = client
        .get(url)
        .send()
        .await
        .map_err(|e| AppError::Other(format!("Lỗi gọi /templates: {}", e)))?;
    handle_response(resp).await
}

pub async fn get_repeat_members(
    client: &reqwest::Client,
    api_url: &str,
    option: &str,
    package_label: &str,
    group: &str,
) -> Result<KisorRepeatMembersResponse, AppError> {
    let url = url::Url::parse_with_params(
        &format!("{}/repeat-members", base_url(api_url)),
        &[
            ("option", option),
            ("package_label", package_label),
            ("group", group),
        ],
    )
    .map_err(|e| AppError::Other(format!("URL không hợp lệ: {}", e)))?;
    let resp = client
        .get(url)
        .send()
        .await
        .map_err(|e| AppError::Other(format!("Lỗi gọi /repeat-members: {}", e)))?;
    handle_response(resp).await
}

pub async fn create_generate_job(
    client: &reqwest::Client,
    api_url: &str,
    req: &KisorGenerateRequest,
) -> Result<KisorJobCreated, AppError> {
    let url = format!("{}/generate", base_url(api_url));
    let resp = client
        .post(&url)
        .json(req)
        .send()
        .await
        .map_err(|e| AppError::Other(format!("Lỗi gọi POST /generate: {}", e)))?;
    handle_response(resp).await
}

pub async fn validate_placeholders(
    client: &reqwest::Client,
    api_url: &str,
    req: &KisorGenerateRequest,
) -> Result<serde_json::Value, AppError> {
    let url = format!("{}/validate-placeholders", base_url(api_url));
    let resp = client
        .post(&url)
        .json(req)
        .send()
        .await
        .map_err(|e| AppError::Other(format!("Lỗi gọi POST /validate-placeholders: {}", e)))?;
    handle_response(resp).await
}

pub async fn get_job_status(
    client: &reqwest::Client,
    api_url: &str,
    job_id: &str,
    log_offset: usize,
) -> Result<serde_json::Value, AppError> {
    let offset_str = log_offset.to_string();
    let url = url::Url::parse_with_params(
        &format!("{}/jobs/{}", base_url(api_url), job_id),
        &[("log_offset", offset_str.as_str())],
    )
    .map_err(|e| AppError::Other(format!("URL không hợp lệ: {}", e)))?;
    let resp = client
        .get(url)
        .send()
        .await
        .map_err(|e| AppError::Other(format!("Lỗi gọi /jobs/{}: {}", job_id, e)))?;
    handle_response(resp).await
}

pub async fn list_jobs(
    client: &reqwest::Client,
    api_url: &str,
    limit: usize,
) -> Result<serde_json::Value, AppError> {
    let limit_str = limit.to_string();
    let url = url::Url::parse_with_params(
        &format!("{}/jobs", base_url(api_url)),
        &[("limit", limit_str.as_str())],
    )
    .map_err(|e| AppError::Other(format!("URL không hợp lệ: {}", e)))?;
    let resp = client
        .get(url)
        .send()
        .await
        .map_err(|e| AppError::Other(format!("Lỗi gọi /jobs: {}", e)))?;
    handle_response(resp).await
}

pub async fn delete_job(
    client: &reqwest::Client,
    api_url: &str,
    job_id: &str,
) -> Result<serde_json::Value, AppError> {
    let url = format!("{}/jobs/{}", base_url(api_url), job_id);
    let resp = client
        .delete(&url)
        .send()
        .await
        .map_err(|e| AppError::Other(format!("Lỗi xóa job {}: {}", job_id, e)))?;
    handle_response(resp).await
}

pub async fn cancel_job(
    client: &reqwest::Client,
    api_url: &str,
    job_id: &str,
) -> Result<serde_json::Value, AppError> {
    let url = format!("{}/jobs/{}/cancel", base_url(api_url), job_id);
    let resp = client
        .post(&url)
        .send()
        .await
        .map_err(|e| AppError::Other(format!("Lỗi hủy job {}: {}", job_id, e)))?;
    handle_response(resp).await
}

pub async fn get_project_config(
    client: &reqwest::Client,
    api_url: &str,
) -> Result<KisorProjectConfig, AppError> {
    let url = format!("{}/config", base_url(api_url));
    let resp = client
        .get(&url)
        .send()
        .await
        .map_err(|e| AppError::Other(format!("Lỗi đọc cấu hình dự án (/config): {}", e)))?;
    handle_response(resp).await
}

pub async fn save_project_config(
    client: &reqwest::Client,
    api_url: &str,
    config: &KisorProjectConfig,
) -> Result<KisorProjectConfig, AppError> {
    let url = format!("{}/config", base_url(api_url));
    let resp = client
        .put(&url)
        .json(config)
        .send()
        .await
        .map_err(|e| AppError::Other(format!("Lỗi lưu cấu hình dự án (/config): {}", e)))?;
    handle_response(resp).await
}

pub async fn msc_lookup(
    client: &reqwest::Client,
    api_url: &str,
    code: &str,
) -> Result<serde_json::Value, AppError> {
    let url = url::Url::parse_with_params(
        &format!("{}/msc/lookup", base_url(api_url)),
        &[("code", code)],
    )
    .map_err(|e| AppError::Other(format!("URL không hợp lệ: {}", e)))?;
    let resp = client
        .get(url)
        .send()
        .await
        .map_err(|e| AppError::Other(format!("Lỗi gọi /msc/lookup: {}", e)))?;
    handle_response(resp).await
}

pub async fn msc_excel_targets(
    client: &reqwest::Client,
    api_url: &str,
) -> Result<serde_json::Value, AppError> {
    let url = format!("{}/msc/excel-targets", base_url(api_url));
    let resp = client
        .get(&url)
        .send()
        .await
        .map_err(|e| AppError::Other(format!("Lỗi gọi /msc/excel-targets: {}", e)))?;
    handle_response(resp).await
}

pub async fn msc_push_to_excel(
    client: &reqwest::Client,
    api_url: &str,
    req: &MscPushExcelRequest,
) -> Result<serde_json::Value, AppError> {
    let url = format!("{}/msc/push-to-excel", base_url(api_url));
    let resp = client
        .post(&url)
        .json(req)
        .send()
        .await
        .map_err(|e| AppError::Other(format!("Lỗi gọi /msc/push-to-excel: {}", e)))?;
    handle_response(resp).await
}

pub async fn list_checkpoints(
    client: &reqwest::Client,
    api_url: &str,
) -> Result<serde_json::Value, AppError> {
    let url = format!("{}/checkpoints", base_url(api_url));
    let resp = client
        .get(&url)
        .send()
        .await
        .map_err(|e| AppError::Other(format!("Lỗi gọi GET /checkpoints: {}", e)))?;
    handle_response(resp).await
}

pub async fn undo_checkpoint(
    client: &reqwest::Client,
    api_url: &str,
    checkpoint_id: &str,
    force: bool,
) -> Result<serde_json::Value, AppError> {
    let url = format!("{}/checkpoints/{}/undo", base_url(api_url), checkpoint_id);
    let resp = client
        .post(&url)
        .json(&serde_json::json!({ "force": force }))
        .send()
        .await
        .map_err(|e| AppError::Other(format!("Lỗi gọi hoàn tác checkpoint {}: {}", checkpoint_id, e)))?;
    handle_response(resp).await
}

pub async fn delete_checkpoint(
    client: &reqwest::Client,
    api_url: &str,
    checkpoint_id: &str,
) -> Result<serde_json::Value, AppError> {
    let url = format!("{}/checkpoints/{}", base_url(api_url), checkpoint_id);
    let resp = client
        .delete(&url)
        .send()
        .await
        .map_err(|e| AppError::Other(format!("Lỗi xóa checkpoint {}: {}", checkpoint_id, e)))?;
    handle_response(resp).await
}

pub async fn clear_checkpoints(
    client: &reqwest::Client,
    api_url: &str,
) -> Result<serde_json::Value, AppError> {
    let url = format!("{}/checkpoints", base_url(api_url));
    let resp = client
        .delete(&url)
        .send()
        .await
        .map_err(|e| AppError::Other(format!("Lỗi xóa toàn bộ checkpoints: {}", e)))?;
    handle_response(resp).await
}

pub async fn excel_clean_preview(
    client: &reqwest::Client,
    api_url: &str,
    req: &ExcelCleanPreviewRequest,
) -> Result<serde_json::Value, AppError> {
    let url = format!("{}/excel/clean-preview", base_url(api_url));
    let resp = client
        .post(&url)
        .json(req)
        .send()
        .await
        .map_err(|e| AppError::Other(format!("Lỗi gọi /excel/clean-preview: {}", e)))?;
    handle_response(resp).await
}

pub async fn excel_clean_apply(
    client: &reqwest::Client,
    api_url: &str,
    req: &ExcelCleanApplyRequest,
) -> Result<serde_json::Value, AppError> {
    let url = format!("{}/excel/clean-apply", base_url(api_url));
    let resp = client
        .post(&url)
        .json(req)
        .send()
        .await
        .map_err(|e| AppError::Other(format!("Lỗi gọi /excel/clean-apply: {}", e)))?;
    handle_response(resp).await
}

pub fn ensure_loopback_api_url(api_url: &str) -> Result<(), AppError> {
    let parsed = url::Url::parse(&base_url(api_url))
        .map_err(|e| AppError::Validation(format!("KisorDoc API URL không hợp lệ: {}", e)))?;
    let host = parsed.host_str().unwrap_or("").to_lowercase();
    if !matches!(host.as_str(), "127.0.0.1" | "localhost" | "::1" | "[::1]") {
        return Err(AppError::Validation(
            "Vì lý do bảo mật, các tính năng AI chỉ truyền API Key tới KisorDoc API chạy cục bộ (127.0.0.1 / localhost).".to_string(),
        ));
    }
    Ok(())
}

pub async fn ai_test_connection(
    client: &reqwest::Client,
    api_url: &str,
    req: &AiTestRequest,
    api_key: Option<&str>,
) -> Result<serde_json::Value, AppError> {
    ensure_loopback_api_url(api_url)?;
    let url = format!("{}/ai/test", base_url(api_url));
    let mut builder = client.post(&url).json(req);
    if let Some(k) = api_key {
        let trimmed = k.trim();
        if !trimmed.is_empty() {
            builder = builder.header("X-AI-API-Key", trimmed);
        }
    }
    let resp = builder
        .send()
        .await
        .map_err(|e| AppError::Other(format!("Lỗi gọi /ai/test: {}", e)))?;
    handle_response(resp).await
}

pub async fn ai_list_models(
    client: &reqwest::Client,
    api_url: &str,
    req: &AiTestRequest,
    api_key: Option<&str>,
) -> Result<serde_json::Value, AppError> {
    ensure_loopback_api_url(api_url)?;
    let url = format!("{}/ai/models", base_url(api_url));
    let mut builder = client.post(&url).json(req);
    if let Some(k) = api_key {
        let trimmed = k.trim();
        if !trimmed.is_empty() {
            builder = builder.header("X-AI-API-Key", trimmed);
        }
    }
    let resp = builder
        .send()
        .await
        .map_err(|e| AppError::Other(format!("Lỗi gọi /ai/models: {}", e)))?;
    handle_response(resp).await
}

pub async fn ai_ocr_status(
    client: &reqwest::Client,
    api_url: &str,
) -> Result<serde_json::Value, AppError> {
    ensure_loopback_api_url(api_url)?;
    let url = format!("{}/ai/ocr-status", base_url(api_url));
    let resp = client
        .get(&url)
        .send()
        .await
        .map_err(|e| AppError::Other(format!("Lỗi gọi /ai/ocr-status: {}", e)))?;
    handle_response(resp).await
}

pub async fn ai_extract_preview(
    client: &reqwest::Client,
    api_url: &str,
    req: &AiExtractPreviewApiRequest,
    api_key: Option<&str>,
) -> Result<serde_json::Value, AppError> {
    ensure_loopback_api_url(api_url)?;
    let url = format!("{}/ai/extract-to-excel-preview", base_url(api_url));
    let mut builder = client
        .post(&url)
        .timeout(std::time::Duration::from_secs(90))
        .json(req);
    if let Some(k) = api_key {
        let trimmed = k.trim();
        if !trimmed.is_empty() {
            builder = builder.header("X-AI-API-Key", trimmed);
        }
    }
    let resp = builder
        .send()
        .await
        .map_err(|e| AppError::Other(format!("Lỗi gọi /ai/extract-to-excel-preview: {}", e)))?;
    handle_response(resp).await
}

pub async fn ai_audit_package(
    client: &reqwest::Client,
    api_url: &str,
    req: &AiAuditPackageApiRequest,
    api_key: Option<&str>,
) -> Result<serde_json::Value, AppError> {
    ensure_loopback_api_url(api_url)?;
    let url = format!("{}/ai/audit-package", base_url(api_url));
    let mut builder = client
        .post(&url)
        .timeout(std::time::Duration::from_secs(60))
        .json(req);
    if let Some(k) = api_key {
        let trimmed = k.trim();
        if !trimmed.is_empty() {
            builder = builder.header("X-AI-API-Key", trimmed);
        }
    }
    let resp = builder
        .send()
        .await
        .map_err(|e| AppError::Other(format!("Lỗi gọi /ai/audit-package: {}", e)))?;
    handle_response(resp).await
}

pub async fn ai_template_diagnose(
    client: &reqwest::Client,
    api_url: &str,
    req: &AiTemplateDiagnoseApiRequest,
    api_key: Option<&str>,
) -> Result<serde_json::Value, AppError> {
    ensure_loopback_api_url(api_url)?;
    let url = format!("{}/ai/template/diagnose", base_url(api_url));
    let mut builder = client
        .post(&url)
        .timeout(std::time::Duration::from_secs(75))
        .json(req);
    if let Some(k) = api_key {
        let trimmed = k.trim();
        if !trimmed.is_empty() {
            builder = builder.header("X-AI-API-Key", trimmed);
        }
    }
    let resp = builder
        .send()
        .await
        .map_err(|e| AppError::Other(format!("Lỗi gọi /ai/template/diagnose: {}", e)))?;
    handle_response(resp).await
}

pub async fn ai_template_apply_patch(
    client: &reqwest::Client,
    api_url: &str,
    req: &AiTemplateApplyPatchApiRequest,
) -> Result<serde_json::Value, AppError> {
    ensure_loopback_api_url(api_url)?;
    let url = format!("{}/ai/template/apply-patch", base_url(api_url));
    let resp = client
        .post(&url)
        .json(req)
        .send()
        .await
        .map_err(|e| AppError::Other(format!("Lỗi gọi /ai/template/apply-patch: {}", e)))?;
    handle_response(resp).await
}

pub async fn ai_template_convert_preview(
    client: &reqwest::Client,
    api_url: &str,
    req: &AiTemplateConvertPreviewApiRequest,
    api_key: Option<&str>,
) -> Result<serde_json::Value, AppError> {
    ensure_loopback_api_url(api_url)?;
    let url = format!("{}/ai/template/convert-preview", base_url(api_url));
    let mut builder = client
        .post(&url)
        .timeout(std::time::Duration::from_secs(90))
        .json(req);
    if let Some(k) = api_key {
        let trimmed = k.trim();
        if !trimmed.is_empty() {
            builder = builder.header("X-AI-API-Key", trimmed);
        }
    }
    let resp = builder
        .send()
        .await
        .map_err(|e| AppError::Other(format!("Lỗi gọi /ai/template/convert-preview: {}", e)))?;
    handle_response(resp).await
}

pub async fn ai_template_convert_save(
    client: &reqwest::Client,
    api_url: &str,
    req: &AiTemplateConvertSaveApiRequest,
) -> Result<serde_json::Value, AppError> {
    ensure_loopback_api_url(api_url)?;
    let url = format!("{}/ai/template/convert-save", base_url(api_url));
    let resp = client
        .post(&url)
        .json(req)
        .send()
        .await
        .map_err(|e| AppError::Other(format!("Lỗi gọi /ai/template/convert-save: {}", e)))?;
    handle_response(resp).await
}

pub async fn docx_nd30_preview(
    client: &reqwest::Client,
    api_url: &str,
    docx_path: &str,
) -> Result<serde_json::Value, AppError> {
    ensure_loopback_api_url(api_url)?;
    let url = format!("{}/docx/nd30-preview", base_url(api_url));
    let resp = client
        .post(&url)
        .json(&serde_json::json!({ "docx_path": docx_path }))
        .send()
        .await
        .map_err(|e| AppError::Other(format!("Lỗi gọi /docx/nd30-preview: {}", e)))?;
    handle_response(resp).await
}

pub async fn docx_nd30_apply(
    client: &reqwest::Client,
    api_url: &str,
    req: &DocxNd30ApplyApiRequest,
) -> Result<serde_json::Value, AppError> {
    ensure_loopback_api_url(api_url)?;
    let url = format!("{}/docx/nd30-apply", base_url(api_url));
    let resp = client
        .post(&url)
        .json(req)
        .send()
        .await
        .map_err(|e| AppError::Other(format!("Lỗi gọi /docx/nd30-apply: {}", e)))?;
    handle_response(resp).await
}

pub async fn docx_spellcheck(
    client: &reqwest::Client,
    api_url: &str,
    req: &DocxSpellcheckApiRequest,
    api_key: Option<&str>,
) -> Result<serde_json::Value, AppError> {
    ensure_loopback_api_url(api_url)?;
    let url = format!("{}/docx/spellcheck", base_url(api_url));
    let mut builder = client
        .post(&url)
        .timeout(std::time::Duration::from_secs(75))
        .json(req);
    if let Some(k) = api_key {
        let trimmed = k.trim();
        if !trimmed.is_empty() {
            builder = builder.header("X-AI-API-Key", trimmed);
        }
    }
    let resp = builder
        .send()
        .await
        .map_err(|e| AppError::Other(format!("Lỗi gọi /docx/spellcheck: {}", e)))?;
    handle_response(resp).await
}

pub async fn docx_spellcheck_exception(
    client: &reqwest::Client,
    api_url: &str,
    term: &str,
) -> Result<serde_json::Value, AppError> {
    ensure_loopback_api_url(api_url)?;
    let url = format!("{}/docx/spellcheck-exception", base_url(api_url));
    let resp = client
        .post(&url)
        .json(&serde_json::json!({ "term": term }))
        .send()
        .await
        .map_err(|e| AppError::Other(format!("Lỗi gọi /docx/spellcheck-exception: {}", e)))?;
    handle_response(resp).await
}

pub async fn download_job_zip(
    client: &reqwest::Client,
    api_url: &str,
    job_id: &str,
    dest_path: &Path,
) -> Result<String, AppError> {
    let url = format!("{}/jobs/{}/files", base_url(api_url), job_id);
    let resp = client
        .get(&url)
        .send()
        .await
        .map_err(|e| AppError::Other(format!("Lỗi tải ZIP job {}: {}", job_id, e)))?;

    if !resp.status().is_success() {
        let status = resp.status();
        let text = resp.text().await.unwrap_or_default();
        return Err(AppError::Other(format!(
            "Tải ZIP thất bại (HTTP {}): {}",
            status.as_u16(),
            text
        )));
    }

    let bytes = resp
        .bytes()
        .await
        .map_err(|e| AppError::Other(format!("Lỗi đọc dữ liệu ZIP: {}", e)))?;

    if let Some(parent) = dest_path.parent() {
        std::fs::create_dir_all(parent)?;
    }
    std::fs::write(dest_path, &bytes)?;
    Ok(dest_path.to_string_lossy().to_string())
}

pub async fn hsmt_parse(
    client: &reqwest::Client,
    api_url: &str,
    req: &HsmtParseApiRequest,
) -> Result<serde_json::Value, AppError> {
    ensure_loopback_api_url(api_url)?;
    let url = format!("{}/hsmt/parse", base_url(api_url));
    let resp = client
        .post(&url)
        .timeout(std::time::Duration::from_secs(180))
        .json(req)
        .send()
        .await
        .map_err(|e| AppError::Other(format!("Lỗi gọi /hsmt/parse: {}", e)))?;
    handle_response(resp).await
}

pub async fn hsmt_prepare(
    client: &reqwest::Client,
    api_url: &str,
    req: &HsmtPrepareApiRequest,
) -> Result<serde_json::Value, AppError> {
    ensure_loopback_api_url(api_url)?;
    let url = format!("{}/hsmt/prepare", base_url(api_url));
    let resp = client
        .post(&url)
        .timeout(std::time::Duration::from_secs(60))
        .json(req)
        .send()
        .await
        .map_err(|e| AppError::Other(format!("Lỗi gọi /hsmt/prepare: {}", e)))?;
    handle_response(resp).await
}

pub async fn hsmt_extract_batch(
    client: &reqwest::Client,
    api_url: &str,
    req: &HsmtExtractBatchApiRequest,
    api_key: Option<&str>,
) -> Result<serde_json::Value, AppError> {
    ensure_loopback_api_url(api_url)?;
    let url = format!("{}/hsmt/extract-batch", base_url(api_url));
    let mut builder = client
        .post(&url)
        .timeout(std::time::Duration::from_secs(420))
        .json(req);
    if let Some(k) = api_key {
        let trimmed = k.trim();
        if !trimmed.is_empty() {
            builder = builder.header("X-AI-API-Key", trimmed);
        }
    }
    let resp = builder
        .send()
        .await
        .map_err(|e| AppError::Other(format!("Lỗi gọi /hsmt/extract-batch: {}", e)))?;
    handle_response(resp).await
}

pub async fn hsmt_check(
    client: &reqwest::Client,
    api_url: &str,
    pkg_dir: &str,
) -> Result<serde_json::Value, AppError> {
    ensure_loopback_api_url(api_url)?;
    let url = format!("{}/hsmt/check", base_url(api_url));
    let resp = client
        .post(&url)
        .timeout(std::time::Duration::from_secs(120))
        .json(&serde_json::json!({ "pkg_dir": pkg_dir }))
        .send()
        .await
        .map_err(|e| AppError::Other(format!("Lỗi gọi /hsmt/check: {}", e)))?;
    handle_response(resp).await
}

pub async fn hsmt_get_result(
    client: &reqwest::Client,
    api_url: &str,
    pkg_dir: &str,
) -> Result<serde_json::Value, AppError> {
    ensure_loopback_api_url(api_url)?;
    let url = url::Url::parse_with_params(
        &format!("{}/hsmt/result", base_url(api_url)),
        &[("pkg_dir", pkg_dir)],
    )
    .map_err(|e| AppError::Other(format!("URL không hợp lệ: {}", e)))?;
    let resp = client
        .get(url)
        .timeout(std::time::Duration::from_secs(30))
        .send()
        .await
        .map_err(|e| AppError::Other(format!("Lỗi gọi /hsmt/result: {}", e)))?;
    handle_response(resp).await
}

pub async fn hsmt_excel_preview(
    client: &reqwest::Client,
    api_url: &str,
    pkg_dir: &str,
    target_filename: &str,
    target_sheet: &str,
) -> Result<serde_json::Value, AppError> {
    ensure_loopback_api_url(api_url)?;
    let url = format!("{}/hsmt/excel-preview", base_url(api_url));
    let resp = client
        .post(&url)
        .timeout(std::time::Duration::from_secs(30))
        .json(&serde_json::json!({
            "pkg_dir": pkg_dir,
            "target_filename": target_filename,
            "target_sheet": target_sheet,
        }))
        .send()
        .await
        .map_err(|e| AppError::Other(format!("Lỗi gọi /hsmt/excel-preview: {}", e)))?;
    handle_response(resp).await
}
