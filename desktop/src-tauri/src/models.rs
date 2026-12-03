use serde::{Deserialize, Serialize};

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct AppConfig {
    #[serde(default = "default_kisor_api_url")]
    pub kisor_api_url: String,
    pub output_dir: String,
}

fn default_kisor_api_url() -> String {
    "http://127.0.0.1:8000".to_string()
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
        }
    }
}
