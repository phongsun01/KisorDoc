use crate::db::chrono_now;
use crate::errors::AppError;
use crate::executors::muse_runner::ProxyConfig;
use crate::kisordoc::{
    self, KisorGenerateRequest, KisorJobCreated, KisorOption, KisorPackage,
};
use crate::models::{
    AccountItem, AppConfig, ModelCapability, ProviderDescriptor, ProxyItem,
};
use crate::state::AppState;
use std::path::PathBuf;
use tauri::State;

// ==========================================
// HELPERS
// ==========================================

fn decrypt_proxy_password(proxy: &ProxyItem) -> Option<String> {
    if let Ok(Some(secret)) =
        crate::secret_store::SecretStore::get_secret(&format!("proxy_{}", proxy.id))
    {
        return Some(secret);
    }

    proxy.encrypted_password.as_ref().map(|enc| {
        use base64::{engine::general_purpose, Engine as _};
        if let Ok(bytes) = general_purpose::STANDARD.decode(enc) {
            let salt = b"xitrum_secret_salt_2026";
            let mut unxored = Vec::new();
            for (i, b) in bytes.iter().enumerate() {
                unxored.push(b ^ salt[i % salt.len()]);
            }
            String::from_utf8_lossy(&unxored).to_string()
        } else {
            enc.clone()
        }
    })
}

fn resolve_proxy_config(state: &AppState, proxy_id: Option<i64>) -> Option<ProxyConfig> {
    let pid = proxy_id?;
    let p = state.db.get_proxy(pid).ok().flatten()?;
    Some(ProxyConfig {
        server: format!("{}://{}:{}", p.scheme, p.host, p.port),
        username: p.username.clone(),
        password: decrypt_proxy_password(&p),
    })
}

fn api_url_from_state(state: &AppState) -> String {
    state
        .db
        .get_config()
        .unwrap_or_default()
        .kisor_api_url
}

// ==========================================
// KISORDOC API COMMANDS
// ==========================================

#[tauri::command]
pub async fn kisor_health(state: State<'_, AppState>) -> Result<serde_json::Value, AppError> {
    let url = api_url_from_state(&state);
    kisordoc::health_check(&state.http_client, &url).await
}

#[tauri::command]
pub async fn kisor_get_options(state: State<'_, AppState>) -> Result<Vec<KisorOption>, AppError> {
    let url = api_url_from_state(&state);
    kisordoc::get_options(&state.http_client, &url).await
}

#[tauri::command]
pub async fn kisor_get_packages(
    option: String,
    state: State<'_, AppState>,
) -> Result<Vec<KisorPackage>, AppError> {
    let url = api_url_from_state(&state);
    kisordoc::get_packages(&state.http_client, &url, &option).await
}

#[tauri::command]
pub async fn kisor_get_templates(
    option: String,
    state: State<'_, AppState>,
) -> Result<Vec<String>, AppError> {
    let url = api_url_from_state(&state);
    kisordoc::get_templates(&state.http_client, &url, &option).await
}

#[tauri::command]
pub async fn kisor_generate(
    request: KisorGenerateRequest,
    state: State<'_, AppState>,
) -> Result<KisorJobCreated, AppError> {
    let url = api_url_from_state(&state);
    kisordoc::create_generate_job(&state.http_client, &url, &request).await
}

#[tauri::command]
pub async fn kisor_get_job(
    job_id: String,
    log_offset: Option<usize>,
    state: State<'_, AppState>,
) -> Result<serde_json::Value, AppError> {
    let url = api_url_from_state(&state);
    kisordoc::get_job_status(&state.http_client, &url, &job_id, log_offset.unwrap_or(0)).await
}

#[tauri::command]
pub async fn kisor_list_jobs(
    limit: Option<usize>,
    state: State<'_, AppState>,
) -> Result<serde_json::Value, AppError> {
    let url = api_url_from_state(&state);
    kisordoc::list_jobs(&state.http_client, &url, limit.unwrap_or(20)).await
}

#[tauri::command]
pub async fn kisor_delete_job(
    job_id: String,
    state: State<'_, AppState>,
) -> Result<serde_json::Value, AppError> {
    let url = api_url_from_state(&state);
    kisordoc::delete_job(&state.http_client, &url, &job_id).await
}

#[tauri::command]
pub async fn kisor_download_job_zip(
    job_id: String,
    dest_path: Option<String>,
    state: State<'_, AppState>,
) -> Result<String, AppError> {
    let cfg = state.db.get_config().unwrap_or_default();
    let target = match dest_path {
        Some(p) if !p.trim().is_empty() => PathBuf::from(p),
        _ => PathBuf::from(&cfg.output_dir).join(format!("kisordoc_{}.zip", &job_id[..job_id.len().min(8)])),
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

// ==========================================
// SETTINGS
// ==========================================

#[tauri::command]
pub fn get_settings(state: State<'_, AppState>) -> Result<AppConfig, AppError> {
    state.db.get_config()
}

#[tauri::command]
pub fn save_settings(config: AppConfig, state: State<'_, AppState>) -> Result<(), AppError> {
    state.db.save_config(&config)
}

// ==========================================
// MUSE SESSION & ACCOUNT MANAGEMENT (GIỮ NGUYÊN TỪ XITRUM-AI-STUDIO)
// ==========================================

#[tauri::command]
pub async fn check_muse_session(
    state: State<'_, AppState>,
) -> Result<serde_json::Value, AppError> {
    let cfg = state.db.get_config().unwrap_or_default();
    let proxy_config = resolve_proxy_config(&state, cfg.active_proxy_id);

    let mut runner = state.muse_runner.lock().await;
    let (ok, msg) = runner
        .check_session(
            Some(cfg.chrome_profile_dir),
            cfg.chrome_path,
            proxy_config,
        )
        .await
        .map_err(|e| AppError::Other(e.to_string()))?;

    Ok(serde_json::json!({
        "ok": ok,
        "message": msg
    }))
}

#[derive(serde::Serialize)]
pub struct CookieSessionResult {
    pub ok: bool,
    pub message: String,
    pub checked_at: u64,
}

#[tauri::command]
pub async fn check_muse_session_by_cookie(
    hatch_sess: String,
    hatch_native_auth_device: String,
    hatch_gw: Option<String>,
    hatch_vml: Option<String>,
) -> Result<CookieSessionResult, AppError> {
    let now = std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .unwrap_or_default()
        .as_secs();

    let sess = hatch_sess.trim();
    let auth_dev = hatch_native_auth_device.trim();

    if sess.is_empty() || auth_dev.is_empty() {
        return Ok(CookieSessionResult {
            ok: false,
            message: "Thiếu cookie bắt buộc: hatch_sess và hatch_native_auth_device không được để trống.".to_string(),
            checked_at: now,
        });
    }

    let mut cookie_parts = vec![
        format!("hatch_sess={}", sess),
        format!("hatch_native_auth_device={}", auth_dev),
    ];
    if let Some(gw) = hatch_gw {
        let gw = gw.trim();
        if !gw.is_empty() {
            cookie_parts.push(format!("hatch_gw={}", gw));
        }
    }
    if let Some(vml) = hatch_vml {
        let vml = vml.trim();
        if !vml.is_empty() {
            cookie_parts.push(format!("hatch_vml={}", vml));
        }
    }
    let cookie_header = cookie_parts.join("; ");

    let client = reqwest::Client::builder()
        .timeout(std::time::Duration::from_secs(15))
        .user_agent("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/130.0.0.0 Safari/537.36")
        .build()
        .map_err(|e| AppError::Other(format!("Lỗi tạo HTTP client: {}", e)))?;

    let res = match client
        .get("https://muse.ai/api/session")
        .header(reqwest::header::COOKIE, &cookie_header)
        .send()
        .await
    {
        Ok(r) => r,
        Err(e) => {
            return Ok(CookieSessionResult {
                ok: false,
                message: format!("Không kết nối được Muse: {}", e),
                checked_at: now,
            });
        }
    };

    let status = res.status();
    if status == reqwest::StatusCode::UNAUTHORIZED || status == reqwest::StatusCode::FORBIDDEN {
        return Ok(CookieSessionResult {
            ok: false,
            message: "Phiên đã hết hạn. Vui lòng đăng nhập lại trên trình duyệt rồi lấy cookie mới.".to_string(),
            checked_at: now,
        });
    }

    if !status.is_success() {
        return Ok(CookieSessionResult {
            ok: false,
            message: format!("Muse trả về mã lỗi HTTP {}.", status.as_u16()),
            checked_at: now,
        });
    }

    let _ = client
        .post("https://muse.ai/api/hatch/vm/wake")
        .header(reqwest::header::COOKIE, &cookie_header)
        .send()
        .await;

    let mut verified = false;
    for _ in 0..5 {
        tokio::time::sleep(tokio::time::Duration::from_secs(2)).await;
        if let Ok(r) = client
            .get("https://muse.ai/api/session")
            .header(reqwest::header::COOKIE, &cookie_header)
            .send()
            .await
        {
            if r.status().is_success() {
                verified = true;
                break;
            }
        }
    }

    if verified {
        Ok(CookieSessionResult {
            ok: true,
            message: "Phiên còn dùng được. Máy ảo Muse.ai đã sẵn sàng!".to_string(),
            checked_at: now,
        })
    } else {
        Ok(CookieSessionResult {
            ok: true,
            message: "Phiên hợp lệ nhưng máy ảo Muse.ai phản hồi chậm. Vui lòng kiểm tra lại sau vài giây.".to_string(),
            checked_at: now,
        })
    }
}

#[tauri::command]
pub async fn list_provider_descriptors() -> Result<Vec<ProviderDescriptor>, AppError> {
    Ok(vec![ProviderDescriptor {
        id: "muse".to_string(),
        name: "Muse.ai Web Automation".to_string(),
        connection_modes: vec!["web_automation".to_string()],
        default_model: "muse-web".to_string(),
        models: vec![ModelCapability {
            id: "muse-web".to_string(),
            name: "Muse Web Session".to_string(),
            supported_operations: vec!["session".to_string()],
            supported_ratios: vec!["16:9".to_string()],
            supported_durations_sec: vec![],
            max_input_images: 0,
            native_audio: false,
            supports_resume: false,
            supports_cancel: false,
            verified: true,
        }],
    }])
}

#[tauri::command]
pub fn list_accounts(
    provider: Option<String>,
    state: State<'_, AppState>,
) -> Result<Vec<AccountItem>, AppError> {
    state.db.list_accounts(provider.as_deref())
}

#[tauri::command]
pub fn save_account(account: AccountItem, state: State<'_, AppState>) -> Result<(), AppError> {
    if let Ok(Some(_existing)) = state.db.get_account(&account.id) {
        state.db.update_account(&account)?;
    } else {
        state.db.insert_account(&account)?;
    }
    Ok(())
}

#[tauri::command]
pub fn delete_account(id: String, state: State<'_, AppState>) -> Result<(), AppError> {
    state.db.delete_account(&id)
}

#[tauri::command]
pub async fn check_account_session(
    id: String,
    state: State<'_, AppState>,
) -> Result<serde_json::Value, AppError> {
    let account = state
        .db
        .get_account(&id)?
        .ok_or_else(|| AppError::NotFound(format!("Không tìm thấy tài khoản '{}'", id)))?;

    let cfg = state.db.get_config().unwrap_or_default();
    let profile_dir = account
        .profile_path
        .clone()
        .filter(|s| !s.trim().is_empty())
        .or(Some(cfg.chrome_profile_dir));
    let proxy_config = resolve_proxy_config(&state, account.proxy_id.or(cfg.active_proxy_id));

    let mut runner = state.muse_runner.lock().await;
    let (ok, msg) = runner
        .check_session(profile_dir, cfg.chrome_path, proxy_config)
        .await
        .map_err(|e| AppError::Other(e.to_string()))?;

    let now = chrono_now();
    let mut updated_acc = account.clone();
    updated_acc.readiness = if ok {
        "ready".to_string()
    } else {
        "login_required".to_string()
    };
    updated_acc.last_checked_at = Some(now);
    let _ = state.db.update_account(&updated_acc);

    Ok(serde_json::json!({
        "ok": ok,
        "message": msg,
        "account_id": id,
        "readiness": updated_acc.readiness,
        "checked_at": now
    }))
}

// ==========================================
// PROXY MANAGEMENT
// ==========================================

#[tauri::command]
pub async fn add_proxies(
    text: String,
    state: State<'_, AppState>,
) -> Result<serde_json::Value, AppError> {
    let mut added = 0;
    let mut invalid = 0;

    for line in text.lines() {
        let trimmed = line.trim();
        if trimmed.is_empty() || trimmed.starts_with('#') {
            continue;
        }

        let (scheme, host, port, username, password) = if trimmed.contains("://") {
            if let Ok(url) = url::Url::parse(trimmed) {
                let s = url.scheme().to_string();
                let h = url.host_str().unwrap_or("").to_string();
                let p = url.port().unwrap_or(80) as i32;
                let u = if !url.username().is_empty() {
                    Some(url.username().to_string())
                } else {
                    None
                };
                let pwd = url.password().map(|p| p.to_string());
                (s, h, p, u, pwd)
            } else {
                invalid += 1;
                continue;
            }
        } else {
            let parts: Vec<&str> = trimmed.split(':').collect();
            if parts.len() == 2 {
                let h = parts[0].to_string();
                if let Ok(p) = parts[1].parse::<i32>() {
                    ("http".to_string(), h, p, None, None)
                } else {
                    invalid += 1;
                    continue;
                }
            } else if parts.len() == 4 {
                let h = parts[0].to_string();
                if let Ok(p) = parts[1].parse::<i32>() {
                    let u = Some(parts[2].to_string());
                    let pwd = Some(parts[3].to_string());
                    ("http".to_string(), h, p, u, pwd)
                } else {
                    invalid += 1;
                    continue;
                }
            } else {
                invalid += 1;
                continue;
            }
        };

        if host.is_empty() || port <= 0 {
            invalid += 1;
            continue;
        }

        let raw_masked = if let Some(ref u) = username {
            format!("{}:{}:{}:***", host, port, u)
        } else {
            format!("{}:{}", host, port)
        };

        let encrypted_pass = password.as_ref().map(|p| {
            use base64::{engine::general_purpose, Engine as _};
            let salt = b"xitrum_secret_salt_2026";
            let mut xored = Vec::new();
            for (i, b) in p.as_bytes().iter().enumerate() {
                xored.push(b ^ salt[i % salt.len()]);
            }
            general_purpose::STANDARD.encode(xored)
        });

        let name = format!("Proxy {}:{}", host, port);
        if let Ok(inserted_id) = state.db.insert_proxy(
            Some(&name),
            &raw_masked,
            &scheme,
            &host,
            port,
            username.as_deref(),
            encrypted_pass.as_deref(),
        ) {
            if let Some(ref pwd) = password {
                if let Ok(()) = crate::secret_store::SecretStore::set_secret(
                    &format!("proxy_{}", inserted_id),
                    pwd,
                ) {
                    let _ = state.db.conn().execute(
                        "UPDATE proxies SET encrypted_password = NULL WHERE id = ?1",
                        rusqlite::params![inserted_id],
                    );
                }
            }
            added += 1;
        }
    }

    Ok(serde_json::json!({
        "added": added,
        "invalid": invalid
    }))
}

#[tauri::command]
pub fn list_proxies(state: State<'_, AppState>) -> Result<Vec<ProxyItem>, AppError> {
    state.db.list_proxies()
}

#[tauri::command]
pub async fn test_proxy(
    proxy_id: i64,
    state: State<'_, AppState>,
) -> Result<serde_json::Value, AppError> {
    let proxy = state
        .db
        .get_proxy(proxy_id)?
        .ok_or_else(|| AppError::Other("Proxy không tồn tại".into()))?;

    let _ = state.db.update_proxy_status(proxy_id, "checking", None, None);

    let start = std::time::Instant::now();
    let proxy_url_str = if let Some(ref u) = proxy.username {
        let pass = decrypt_proxy_password(&proxy).unwrap_or_default();
        format!(
            "{}://{}:{}@{}:{}",
            proxy.scheme, u, pass, proxy.host, proxy.port
        )
    } else {
        format!("{}://{}:{}", proxy.scheme, proxy.host, proxy.port)
    };

    let client_builder = reqwest::Client::builder().timeout(std::time::Duration::from_secs(8));

    let client = match reqwest::Proxy::all(&proxy_url_str) {
        Ok(p) => client_builder
            .proxy(p)
            .build()
            .map_err(|e| AppError::Other(e.to_string()))?,
        Err(e) => {
            let _ = state.db.update_proxy_status(proxy_id, "dead", None, None);
            return Ok(serde_json::json!({
                "ok": false,
                "error": e.to_string()
            }));
        }
    };

    match client.get("https://api.ipify.org?format=json").send().await {
        Ok(resp) => {
            let latency = start.elapsed().as_millis() as i32;
            if resp.status().is_success() {
                let body: serde_json::Value = resp.json().await.unwrap_or_default();
                let ip = body
                    .get("ip")
                    .and_then(|v| v.as_str())
                    .unwrap_or("")
                    .to_string();
                let _ = state
                    .db
                    .update_proxy_status(proxy_id, "ok", Some(&ip), Some(latency));
                Ok(serde_json::json!({
                    "ok": true,
                    "ip": ip,
                    "latency_ms": latency
                }))
            } else {
                let _ = state.db.update_proxy_status(proxy_id, "dead", None, None);
                Ok(serde_json::json!({
                    "ok": false,
                    "error": format!("HTTP Status: {}", resp.status())
                }))
            }
        }
        Err(e) => {
            let _ = state.db.update_proxy_status(proxy_id, "dead", None, None);
            Ok(serde_json::json!({
                "ok": false,
                "error": e.to_string()
            }))
        }
    }
}

#[tauri::command]
pub fn delete_proxy(proxy_id: i64, state: State<'_, AppState>) -> Result<(), AppError> {
    state.db.delete_proxy(proxy_id)
}

#[tauri::command]
pub fn delete_dead_proxies(state: State<'_, AppState>) -> Result<usize, AppError> {
    state.db.delete_dead_proxies()
}
