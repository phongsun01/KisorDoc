use serde::{Deserialize, Serialize};

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct AppConfig {
    #[serde(default = "default_kisor_api_url")]
    pub kisor_api_url: String,
    pub output_dir: String,
    #[serde(default = "default_theme")]
    pub theme: String,
}

fn default_kisor_api_url() -> String {
    "http://127.0.0.1:8000".to_string()
}

fn default_theme() -> String {
    "notion".to_string()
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
        }
    }
}
