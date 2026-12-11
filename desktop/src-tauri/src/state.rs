use crate::errors::AppError;
use crate::models::AppConfig;
use std::path::PathBuf;
use std::sync::Mutex;

pub struct AppState {
    pub config_path: PathBuf,
    pub config: Mutex<AppConfig>,
    pub http_client: reqwest::Client,
}

impl AppState {
    pub fn new(config_path: PathBuf) -> Self {
        let mut initial_config = if config_path.is_file() {
            std::fs::read_to_string(&config_path)
                .ok()
                .and_then(|s| serde_json::from_str::<AppConfig>(&s).ok())
                .unwrap_or_default()
        } else {
            AppConfig::default()
        };
        if initial_config.ai_provider == "gemini" && initial_config.ai_model == "gemini-2.5-flash-lite" {
            initial_config.ai_model = "gemini-3.5-flash-lite".to_string();
        }

        let http_client = reqwest::Client::builder()
            .timeout(std::time::Duration::from_secs(30))
            .build()
            .expect("Failed to create HTTP client");

        Self {
            config_path,
            config: Mutex::new(initial_config),
            http_client,
        }
    }

    pub fn get_config(&self) -> AppConfig {
        self.config.lock().expect("Config mutex poisoned").clone()
    }

    pub fn vault_path(&self) -> PathBuf {
        self.config_path.with_file_name("ai_vault.dat")
    }

    pub fn save_config(&self, new_cfg: &AppConfig) -> Result<(), AppError> {
        let mut normalized = new_cfg.clone();
        if normalized.output_dir.trim().is_empty() {
            normalized.output_dir = AppConfig::default().output_dir;
        }
        if normalized.kisor_api_url.trim().is_empty() {
            normalized.kisor_api_url = AppConfig::default().kisor_api_url;
        }
        if normalized.theme.trim().is_empty() {
            normalized.theme = AppConfig::default().theme;
        }
        if normalized.ai_provider.trim().is_empty() {
            normalized.ai_provider = AppConfig::default().ai_provider;
        }
        if normalized.ai_model.trim().is_empty() {
            normalized.ai_model = AppConfig::default().ai_model;
        }
        if normalized.ai_max_file_mb == 0 {
            normalized.ai_max_file_mb = 15;
        }
        if normalized.ai_max_pdf_pages == 0 {
            normalized.ai_max_pdf_pages = 20;
        }
        if let Some(parent) = self.config_path.parent() {
            std::fs::create_dir_all(parent)?;
        }
        let json = serde_json::to_string_pretty(&normalized)?;
        std::fs::write(&self.config_path, json)?;
        *self.config.lock().expect("Config mutex poisoned") = normalized;
        Ok(())
    }
}
