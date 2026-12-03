use serde::{Deserialize, Serialize};

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct AccountItem {
    pub id: String,
    pub provider: String,
    pub name: String,
    pub profile_path: Option<String>,
    pub proxy_id: Option<i64>,
    pub readiness: String, // "ready", "login_required", "needs_login", "cooldown", "error"
    pub cooldown_until: Option<i64>,
    pub max_concurrency: usize,
    pub last_checked_at: Option<i64>,
    pub created_at: i64,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct ModelCapability {
    pub id: String,
    pub name: String,
    pub supported_operations: Vec<String>,
    pub supported_ratios: Vec<String>,
    pub supported_durations_sec: Vec<f32>,
    pub max_input_images: usize,
    pub native_audio: bool,
    pub supports_resume: bool,
    pub supports_cancel: bool,
    pub verified: bool,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct ProviderDescriptor {
    pub id: String,
    pub name: String,
    pub connection_modes: Vec<String>,
    pub models: Vec<ModelCapability>,
    pub default_model: String,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct ProxyItem {
    pub id: i64,
    pub name: Option<String>,
    pub raw_masked: String,
    pub scheme: String,
    pub host: String,
    pub port: i32,
    pub username: Option<String>,
    #[serde(skip_serializing)]
    pub encrypted_password: Option<String>,
    pub status: String, // "unknown", "ok", "dead", "checking"
    pub ip: Option<String>,
    pub latency_ms: Option<i32>,
    pub checked_at: Option<f64>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct AppConfig {
    #[serde(default = "default_kisor_api_url")]
    pub kisor_api_url: String,
    pub output_dir: String,
    pub chrome_path: Option<String>,
    pub chrome_profile_dir: String,
    pub active_proxy_id: Option<i64>,
}

fn default_kisor_api_url() -> String {
    "http://127.0.0.1:8000".to_string()
}

impl Default for AppConfig {
    fn default() -> Self {
        let default_profile = if let Some(data_dir) = dirs::data_local_dir() {
            data_dir
                .join("XitrumAI")
                .join("chrome-profile")
                .to_string_lossy()
                .to_string()
        } else {
            let local_data = std::env::var("LOCALAPPDATA")
                .unwrap_or_else(|_| "C:\\Users\\Default\\AppData\\Local".to_string());
            format!("{}\\XitrumAI\\chrome-profile", local_data)
        };

        let default_output = if let Some(doc_dir) = dirs::document_dir() {
            doc_dir
                .join("KisorDoc_Outputs")
                .to_string_lossy()
                .to_string()
        } else {
            ".".to_string()
        };

        Self {
            kisor_api_url: default_kisor_api_url(),
            output_dir: default_output,
            chrome_path: None,
            chrome_profile_dir: default_profile,
            active_proxy_id: None,
        }
    }
}
