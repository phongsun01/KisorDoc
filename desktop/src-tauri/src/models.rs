use serde::{Deserialize, Serialize};

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct AppConfig {
    #[serde(default = "default_kisor_api_url")]
    pub kisor_api_url: String,
    pub output_dir: String,
    #[serde(default = "default_theme")]
    pub theme: String,

    // Wave 2A: BYOK AI settings (non-sensitive; API key is stored encrypted in ai_vault.dat via DPAPI)
    #[serde(default = "default_ai_provider")]
    pub ai_provider: String,
    #[serde(default)]
    pub ai_base_url: String,
    #[serde(default = "default_ai_model")]
    pub ai_model: String,
    #[serde(default = "default_true")]
    pub ai_confirm_before_write: bool,
    #[serde(default = "default_ai_max_file_mb")]
    pub ai_max_file_mb: u32,
    #[serde(default = "default_ai_max_pdf_pages")]
    pub ai_max_pdf_pages: u32,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct AiConfigView {
    pub ai_provider: String,
    pub ai_base_url: String,
    pub ai_model: String,
    pub ai_confirm_before_write: bool,
    pub ai_max_file_mb: u32,
    pub ai_max_pdf_pages: u32,
    pub has_api_key: bool,
    pub saved_providers: Vec<String>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct AiSaveConfigPayload {
    pub ai_provider: String,
    #[serde(default)]
    pub ai_base_url: String,
    pub ai_model: String,
    #[serde(default = "default_true")]
    pub ai_confirm_before_write: bool,
    #[serde(default = "default_ai_max_file_mb")]
    pub ai_max_file_mb: u32,
    #[serde(default = "default_ai_max_pdf_pages")]
    pub ai_max_pdf_pages: u32,
    /// Optional new API key; if Some and non-empty, encrypted into DPAPI vault for ai_provider.
    pub api_key: Option<String>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct AiTestConnectionPayload {
    pub ai_provider: String,
    #[serde(default)]
    pub ai_base_url: String,
    pub ai_model: String,
    /// Optional unsaved draft API key entered in the form; if empty/None, uses saved key from DPAPI vault.
    pub api_key: Option<String>,
}

fn default_kisor_api_url() -> String {
    "http://127.0.0.1:8000".to_string()
}

fn default_theme() -> String {
    "notion".to_string()
}

fn default_ai_provider() -> String {
    "gemini".to_string()
}

fn default_ai_model() -> String {
    "gemini-3.5-flash-lite".to_string()
}

fn default_true() -> bool {
    true
}

fn default_ai_max_file_mb() -> u32 {
    15
}

fn default_ai_max_pdf_pages() -> u32 {
    20
}

impl Default for AppConfig {
    fn default() -> Self {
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
            theme: default_theme(),
            ai_provider: default_ai_provider(),
            ai_base_url: String::new(),
            ai_model: default_ai_model(),
            ai_confirm_before_write: true,
            ai_max_file_mb: default_ai_max_file_mb(),
            ai_max_pdf_pages: default_ai_max_pdf_pages(),
        }
    }
}
