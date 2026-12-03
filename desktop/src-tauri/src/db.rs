use crate::errors::AppError;
use crate::models::{AccountItem, AppConfig, ProxyItem};
use rusqlite::{params, Connection, OptionalExtension};
use std::sync::{Mutex, MutexGuard};

pub fn chrono_now() -> i64 {
    std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .unwrap_or_default()
        .as_secs() as i64
}

pub struct Database {
    conn: Mutex<Connection>,
}

impl Database {
    pub fn new(db_path: &str) -> Result<Self, AppError> {
        let conn = Connection::open(db_path)?;
        conn.execute_batch(
            "
            PRAGMA journal_mode = WAL;
            PRAGMA foreign_keys = ON;

            CREATE TABLE IF NOT EXISTS settings (
                key TEXT PRIMARY KEY,
                value TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS proxies (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT,
                raw_masked TEXT NOT NULL,
                scheme TEXT NOT NULL DEFAULT 'http',
                host TEXT NOT NULL,
                port INTEGER NOT NULL,
                username TEXT,
                encrypted_password TEXT,
                status TEXT NOT NULL DEFAULT 'unknown',
                ip TEXT,
                latency_ms INTEGER,
                checked_at REAL
            );

            CREATE TABLE IF NOT EXISTS accounts (
                id TEXT PRIMARY KEY,
                provider TEXT NOT NULL,
                name TEXT NOT NULL,
                profile_path TEXT,
                proxy_id INTEGER,
                readiness TEXT NOT NULL DEFAULT 'ready',
                cooldown_until INTEGER,
                max_concurrency INTEGER NOT NULL DEFAULT 1,
                last_checked_at INTEGER,
                created_at INTEGER NOT NULL
            );
            ",
        )?;
        Ok(Self {
            conn: Mutex::new(conn),
        })
    }

    pub fn conn(&self) -> MutexGuard<'_, Connection> {
        self.conn.lock().expect("Database mutex poisoned")
    }

    pub fn get_config(&self) -> Result<AppConfig, AppError> {
        let conn = self.conn();
        let val: Option<String> = conn
            .query_row(
                "SELECT value FROM settings WHERE key = 'app_config'",
                [],
                |row| row.get(0),
            )
            .optional()?;

        if let Some(json_str) = val {
            let cfg: AppConfig = serde_json::from_str(&json_str).unwrap_or_default();
            Ok(cfg)
        } else {
            Ok(AppConfig::default())
        }
    }

    pub fn save_config(&self, config: &AppConfig) -> Result<(), AppError> {
        let conn = self.conn();
        let json_str = serde_json::to_string(config)?;
        conn.execute(
            "INSERT INTO settings (key, value) VALUES ('app_config', ?1)
             ON CONFLICT(key) DO UPDATE SET value = excluded.value",
            params![json_str],
        )?;
        Ok(())
    }

    // ==========================================
    // PROXIES
    // ==========================================

    pub fn insert_proxy(
        &self,
        name: Option<&str>,
        raw_masked: &str,
        scheme: &str,
        host: &str,
        port: i32,
        username: Option<&str>,
        encrypted_password: Option<&str>,
    ) -> Result<i64, AppError> {
        let conn = self.conn();
        conn.execute(
            "INSERT INTO proxies (name, raw_masked, scheme, host, port, username, encrypted_password, status)
             VALUES (?1, ?2, ?3, ?4, ?5, ?6, ?7, 'unknown')",
            params![
                name,
                raw_masked,
                scheme,
                host,
                port,
                username,
                encrypted_password
            ],
        )?;
        Ok(conn.last_insert_rowid())
    }

    pub fn list_proxies(&self) -> Result<Vec<ProxyItem>, AppError> {
        let conn = self.conn();
        let mut stmt = conn.prepare(
            "SELECT id, name, raw_masked, scheme, host, port, username, encrypted_password, status, ip, latency_ms, checked_at
             FROM proxies ORDER BY id DESC",
        )?;
        let rows = stmt
            .query_map([], |row| {
                Ok(ProxyItem {
                    id: row.get(0)?,
                    name: row.get(1)?,
                    raw_masked: row.get(2)?,
                    scheme: row.get(3)?,
                    host: row.get(4)?,
                    port: row.get(5)?,
                    username: row.get(6)?,
                    encrypted_password: row.get(7)?,
                    status: row.get(8)?,
                    ip: row.get(9)?,
                    latency_ms: row.get(10)?,
                    checked_at: row.get(11)?,
                })
            })?
            .collect::<Result<Vec<_>, _>>()?;
        Ok(rows)
    }

    pub fn get_proxy(&self, id: i64) -> Result<Option<ProxyItem>, AppError> {
        let conn = self.conn();
        let item = conn
            .query_row(
                "SELECT id, name, raw_masked, scheme, host, port, username, encrypted_password, status, ip, latency_ms, checked_at
                 FROM proxies WHERE id = ?1",
                params![id],
                |row| {
                    Ok(ProxyItem {
                        id: row.get(0)?,
                        name: row.get(1)?,
                        raw_masked: row.get(2)?,
                        scheme: row.get(3)?,
                        host: row.get(4)?,
                        port: row.get(5)?,
                        username: row.get(6)?,
                        encrypted_password: row.get(7)?,
                        status: row.get(8)?,
                        ip: row.get(9)?,
                        latency_ms: row.get(10)?,
                        checked_at: row.get(11)?,
                    })
                },
            )
            .optional()?;
        Ok(item)
    }

    pub fn update_proxy_status(
        &self,
        id: i64,
        status: &str,
        ip: Option<&str>,
        latency_ms: Option<i32>,
    ) -> Result<(), AppError> {
        let conn = self.conn();
        let now = chrono_now() as f64;
        conn.execute(
            "UPDATE proxies SET status = ?1, ip = ?2, latency_ms = ?3, checked_at = ?4 WHERE id = ?5",
            params![status, ip, latency_ms, now, id],
        )?;
        Ok(())
    }

    pub fn delete_proxy(&self, id: i64) -> Result<(), AppError> {
        let conn = self.conn();
        conn.execute("DELETE FROM proxies WHERE id = ?1", params![id])?;
        Ok(())
    }

    pub fn delete_dead_proxies(&self) -> Result<usize, AppError> {
        let conn = self.conn();
        let count = conn.execute("DELETE FROM proxies WHERE status = 'dead'", [])?;
        Ok(count)
    }

    // ==========================================
    // ACCOUNTS (MUSE)
    // ==========================================

    pub fn insert_account(&self, account: &AccountItem) -> Result<(), AppError> {
        let conn = self.conn();
        conn.execute(
            "INSERT INTO accounts (id, provider, name, profile_path, proxy_id, readiness, cooldown_until, max_concurrency, last_checked_at, created_at)
             VALUES (?1, ?2, ?3, ?4, ?5, ?6, ?7, ?8, ?9, ?10)",
            params![
                account.id,
                account.provider,
                account.name,
                account.profile_path,
                account.proxy_id,
                account.readiness,
                account.cooldown_until,
                account.max_concurrency as i64,
                account.last_checked_at,
                account.created_at,
            ],
        )?;
        Ok(())
    }

    pub fn update_account(&self, account: &AccountItem) -> Result<(), AppError> {
        let conn = self.conn();
        conn.execute(
            "UPDATE accounts SET provider = ?1, name = ?2, profile_path = ?3, proxy_id = ?4, readiness = ?5, cooldown_until = ?6, max_concurrency = ?7, last_checked_at = ?8
             WHERE id = ?9",
            params![
                account.provider,
                account.name,
                account.profile_path,
                account.proxy_id,
                account.readiness,
                account.cooldown_until,
                account.max_concurrency as i64,
                account.last_checked_at,
                account.id,
            ],
        )?;
        Ok(())
    }

    pub fn get_account(&self, id: &str) -> Result<Option<AccountItem>, AppError> {
        let conn = self.conn();
        let item = conn
            .query_row(
                "SELECT id, provider, name, profile_path, proxy_id, readiness, cooldown_until, max_concurrency, last_checked_at, created_at
                 FROM accounts WHERE id = ?1",
                params![id],
                |row| {
                    let mc: i64 = row.get(7)?;
                    Ok(AccountItem {
                        id: row.get(0)?,
                        provider: row.get(1)?,
                        name: row.get(2)?,
                        profile_path: row.get(3)?,
                        proxy_id: row.get(4)?,
                        readiness: row.get(5)?,
                        cooldown_until: row.get(6)?,
                        max_concurrency: mc.max(1) as usize,
                        last_checked_at: row.get(8)?,
                        created_at: row.get(9)?,
                    })
                },
            )
            .optional()?;
        Ok(item)
    }

    pub fn list_accounts(&self, provider: Option<&str>) -> Result<Vec<AccountItem>, AppError> {
        let conn = self.conn();
        let map_row = |row: &rusqlite::Row| -> rusqlite::Result<AccountItem> {
            let mc: i64 = row.get(7)?;
            Ok(AccountItem {
                id: row.get(0)?,
                provider: row.get(1)?,
                name: row.get(2)?,
                profile_path: row.get(3)?,
                proxy_id: row.get(4)?,
                readiness: row.get(5)?,
                cooldown_until: row.get(6)?,
                max_concurrency: mc.max(1) as usize,
                last_checked_at: row.get(8)?,
                created_at: row.get(9)?,
            })
        };

        if let Some(p) = provider {
            let mut stmt = conn.prepare(
                "SELECT id, provider, name, profile_path, proxy_id, readiness, cooldown_until, max_concurrency, last_checked_at, created_at
                 FROM accounts WHERE provider = ?1 ORDER BY created_at DESC",
            )?;
            let rows = stmt.query_map(params![p], map_row)?.collect::<Result<Vec<_>, _>>()?;
            Ok(rows)
        } else {
            let mut stmt = conn.prepare(
                "SELECT id, provider, name, profile_path, proxy_id, readiness, cooldown_until, max_concurrency, last_checked_at, created_at
                 FROM accounts ORDER BY created_at DESC",
            )?;
            let rows = stmt.query_map([], map_row)?.collect::<Result<Vec<_>, _>>()?;
            Ok(rows)
        }
    }

    pub fn delete_account(&self, id: &str) -> Result<(), AppError> {
        let conn = self.conn();
        conn.execute("DELETE FROM accounts WHERE id = ?1", params![id])?;
        Ok(())
    }
}
