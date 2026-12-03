use crate::db::Database;
use crate::executors::muse_runner::MuseRunner;
use std::sync::Arc;
use tokio::sync::Mutex;

pub struct AppState {
    pub db: Arc<Database>,
    pub muse_runner: Arc<Mutex<MuseRunner>>,
    pub http_client: reqwest::Client,
    pub app_handle: tauri::AppHandle,
}

impl AppState {
    pub fn new(db_path: &str, app_handle: tauri::AppHandle) -> Self {
        let db = Arc::new(Database::new(db_path).expect("Failed to initialize SQLite database"));
        let muse_runner = Arc::new(Mutex::new(MuseRunner::with_app_handle(app_handle.clone())));
        let http_client = reqwest::Client::builder()
            .timeout(std::time::Duration::from_secs(30))
            .build()
            .expect("Failed to create HTTP client");

        Self {
            db,
            muse_runner,
            http_client,
            app_handle,
        }
    }
}
