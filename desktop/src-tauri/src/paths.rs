use std::path::PathBuf;
use tauri::{AppHandle, Manager};

/// Bộ định vị đường dẫn tài nguyên cho cả môi trường phát triển (cargo run)
/// và môi trường ứng dụng đã đóng gói (.app / installer).
pub struct PathResolver;

impl PathResolver {
    /// Định vị entrypoint của sidecar-muse runner
    pub fn resolve_muse_runner(app: &AppHandle) -> Option<PathBuf> {
        let candidates = vec![
            // Trong bundle resources
            app.path()
                .resource_dir()
                .ok()
                .map(|d| d.join("sidecar-muse").join("runner.mjs")),
            app.path()
                .resource_dir()
                .ok()
                .map(|d| d.join("resources").join("sidecar-muse").join("runner.mjs")),
            // Trong dev mode qua CARGO_MANIFEST_DIR
            std::env::var("CARGO_MANIFEST_DIR")
                .ok()
                .map(|d| PathBuf::from(d).join("..").join("sidecar-muse").join("runner.mjs")),
            // Trong CWD hoặc parent của CWD
            std::env::current_dir()
                .ok()
                .map(|d| d.join("sidecar-muse").join("runner.mjs")),
            std::env::current_dir()
                .ok()
                .map(|d| d.join("..").join("sidecar-muse").join("runner.mjs")),
        ];

        candidates.into_iter().flatten().find(|p| p.is_file())
    }
}
