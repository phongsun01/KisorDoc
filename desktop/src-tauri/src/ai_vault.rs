use crate::errors::AppError;
use std::collections::HashMap;
use std::path::Path;

const VAULT_ENTROPY: &[u8] = b"KisorDoc.Desktop.AiKeyVault.v1";

#[cfg(windows)]
mod dpapi {
    use crate::errors::AppError;
    use std::ffi::c_void;
    use std::ptr;

    #[repr(C)]
    struct CryptIntegerBlob {
        cb_data: u32,
        pb_data: *mut u8,
    }

    const CRYPTPROTECT_UI_FORBIDDEN: u32 = 0x1;

    #[link(name = "Crypt32")]
    extern "system" {
        fn CryptProtectData(
            p_data_in: *const CryptIntegerBlob,
            sz_data_descr: *const u16,
            p_optional_entropy: *const CryptIntegerBlob,
            pv_reserved: *mut c_void,
            p_prompt_struct: *mut c_void,
            dw_flags: u32,
            p_data_out: *mut CryptIntegerBlob,
        ) -> i32;

        fn CryptUnprotectData(
            p_data_in: *const CryptIntegerBlob,
            ppsz_data_descr: *mut *mut u16,
            p_optional_entropy: *const CryptIntegerBlob,
            pv_reserved: *mut c_void,
            p_prompt_struct: *mut c_void,
            dw_flags: u32,
            p_data_out: *mut CryptIntegerBlob,
        ) -> i32;
    }

    #[link(name = "Kernel32")]
    extern "system" {
        fn LocalFree(h_mem: *mut c_void) -> *mut c_void;
        fn GetLastError() -> u32;
    }

    pub fn protect(plaintext: &[u8], entropy: &[u8]) -> Result<Vec<u8>, AppError> {
        let in_blob = CryptIntegerBlob {
            cb_data: plaintext.len() as u32,
            pb_data: plaintext.as_ptr() as *mut u8,
        };
        let entropy_blob = CryptIntegerBlob {
            cb_data: entropy.len() as u32,
            pb_data: entropy.as_ptr() as *mut u8,
        };
        let mut out_blob = CryptIntegerBlob {
            cb_data: 0,
            pb_data: ptr::null_mut(),
        };

        let ok = unsafe {
            CryptProtectData(
                &in_blob,
                ptr::null(),
                &entropy_blob,
                ptr::null_mut(),
                ptr::null_mut(),
                CRYPTPROTECT_UI_FORBIDDEN,
                &mut out_blob,
            )
        };
        if ok == 0 {
            let code = unsafe { GetLastError() };
            return Err(AppError::Other(format!(
                "Mã hóa Windows DPAPI thất bại (mã lỗi Win32: {})",
                code
            )));
        }

        let slice = unsafe {
            std::slice::from_raw_parts(out_blob.pb_data as *const u8, out_blob.cb_data as usize)
        };
        let result = slice.to_vec();
        unsafe {
            LocalFree(out_blob.pb_data as *mut c_void);
        }
        Ok(result)
    }

    pub fn unprotect(ciphertext: &[u8], entropy: &[u8]) -> Result<Vec<u8>, AppError> {
        let in_blob = CryptIntegerBlob {
            cb_data: ciphertext.len() as u32,
            pb_data: ciphertext.as_ptr() as *mut u8,
        };
        let entropy_blob = CryptIntegerBlob {
            cb_data: entropy.len() as u32,
            pb_data: entropy.as_ptr() as *mut u8,
        };
        let mut out_blob = CryptIntegerBlob {
            cb_data: 0,
            pb_data: ptr::null_mut(),
        };

        let ok = unsafe {
            CryptUnprotectData(
                &in_blob,
                ptr::null_mut(),
                &entropy_blob,
                ptr::null_mut(),
                ptr::null_mut(),
                CRYPTPROTECT_UI_FORBIDDEN,
                &mut out_blob,
            )
        };
        if ok == 0 {
            let code = unsafe { GetLastError() };
            return Err(AppError::Other(format!(
                "Không thể giải mã ai_vault.dat bằng Windows DPAPI (mã lỗi Win32: {}). Nếu bạn vừa đổi tài khoản Windows hoặc chép từ máy khác, vui lòng xóa và nhập lại API Key.",
                code
            )));
        }

        let slice = unsafe {
            std::slice::from_raw_parts(out_blob.pb_data as *const u8, out_blob.cb_data as usize)
        };
        let result = slice.to_vec();
        unsafe {
            ptr::write_bytes(out_blob.pb_data, 0, out_blob.cb_data as usize);
            LocalFree(out_blob.pb_data as *mut c_void);
        }
        Ok(result)
    }
}

#[cfg(not(windows))]
mod dpapi {
    use crate::errors::AppError;

    pub fn protect(_plaintext: &[u8], _entropy: &[u8]) -> Result<Vec<u8>, AppError> {
        Err(AppError::Other(
            "Windows DPAPI chỉ hỗ trợ trên hệ điều hành Windows.".to_string(),
        ))
    }

    pub fn unprotect(_ciphertext: &[u8], _entropy: &[u8]) -> Result<Vec<u8>, AppError> {
        Err(AppError::Other(
            "Windows DPAPI chỉ hỗ trợ trên hệ điều hành Windows.".to_string(),
        ))
    }
}

fn normalize_provider(provider: &str) -> String {
    let p = provider.trim().to_lowercase();
    if p.is_empty() {
        "gemini".to_string()
    } else {
        p
    }
}

fn read_vault_map(vault_path: &Path) -> Result<HashMap<String, String>, AppError> {
    if !vault_path.is_file() {
        return Ok(HashMap::new());
    }
    let encrypted = std::fs::read(vault_path)?;
    if encrypted.is_empty() {
        return Ok(HashMap::new());
    }
    let decrypted = dpapi::unprotect(&encrypted, VAULT_ENTROPY)?;
    let map: HashMap<String, String> = serde_json::from_slice(&decrypted)?;
    Ok(map)
}

fn write_vault_map(vault_path: &Path, map: &HashMap<String, String>) -> Result<(), AppError> {
    if map.is_empty() {
        if vault_path.is_file() {
            let _ = std::fs::remove_file(vault_path);
        }
        return Ok(());
    }
    if let Some(parent) = vault_path.parent() {
        std::fs::create_dir_all(parent)?;
    }
    let plaintext = serde_json::to_vec(map)?;
    let encrypted = dpapi::protect(&plaintext, VAULT_ENTROPY)?;
    let tmp_path = vault_path.with_extension("dat.tmp");
    std::fs::write(&tmp_path, &encrypted)?;
    std::fs::rename(&tmp_path, vault_path)?;
    Ok(())
}

pub fn save_api_key(vault_path: &Path, provider: &str, api_key: &str) -> Result<(), AppError> {
    let trimmed = api_key.trim();
    if trimmed.is_empty() {
        return Err(AppError::Validation(
            "API Key không được để trống.".to_string(),
        ));
    }
    // Nếu file vault cũ bị lỗi DPAPI do đổi user/máy, ghi đè mới thay vì kẹt vĩnh viễn
    let mut map = read_vault_map(vault_path).unwrap_or_default();
    map.insert(normalize_provider(provider), trimmed.to_string());
    write_vault_map(vault_path, &map)
}

pub fn get_api_key(vault_path: &Path, provider: &str) -> Result<Option<String>, AppError> {
    let map = read_vault_map(vault_path)?;
    let key = map
        .get(&normalize_provider(provider))
        .map(|s| s.trim().to_string())
        .filter(|s| !s.is_empty());
    Ok(key)
}

pub fn has_api_key(vault_path: &Path, provider: &str) -> bool {
    match get_api_key(vault_path, provider) {
        Ok(Some(k)) => !k.is_empty(),
        _ => false,
    }
}

pub fn list_saved_providers(vault_path: &Path) -> Vec<String> {
    match read_vault_map(vault_path) {
        Ok(map) => {
            let mut keys: Vec<String> = map
                .into_iter()
                .filter(|(_, v)| !v.trim().is_empty())
                .map(|(k, _)| k)
                .collect();
            keys.sort();
            keys
        }
        Err(_) => Vec::new(),
    }
}

pub fn clear_api_key(vault_path: &Path, provider: Option<&str>) -> Result<(), AppError> {
    match provider {
        None => {
            if vault_path.is_file() {
                std::fs::remove_file(vault_path)?;
            }
            Ok(())
        }
        Some(p) => {
            if !vault_path.is_file() {
                return Ok(());
            }
            match read_vault_map(vault_path) {
                Ok(mut map) => {
                    map.remove(&normalize_provider(p));
                    write_vault_map(vault_path, &map)
                }
                Err(_) => {
                    // Nếu vault hỏng không đọc được thì xóa hẳn file vault
                    let _ = std::fs::remove_file(vault_path);
                    Ok(())
                }
            }
        }
    }
}

#[cfg(all(test, windows))]
mod tests {
    use super::*;

    #[test]
    fn test_dpapi_vault_roundtrip_and_no_plaintext_on_disk() {
        let tmp_dir = std::env::temp_dir().join(format!("kisordoc_vault_test_{}", std::process::id()));
        let _ = std::fs::remove_dir_all(&tmp_dir);
        std::fs::create_dir_all(&tmp_dir).unwrap();
        let vault_file = tmp_dir.join("ai_vault.dat");

        let secret_gemini = "AIzaSyTestSecretKey_1234567890";
        let secret_deepseek = "sk-deepseek-secret-abcdef";

        save_api_key(&vault_file, "gemini", secret_gemini).unwrap();
        save_api_key(&vault_file, "deepseek", secret_deepseek).unwrap();

        assert!(vault_file.is_file());
        let raw_bytes = std::fs::read(&vault_file).unwrap();
        let raw_lossy = String::from_utf8_lossy(&raw_bytes);
        assert!(!raw_lossy.contains(secret_gemini));
        assert!(!raw_lossy.contains(secret_deepseek));

        assert!(has_api_key(&vault_file, "gemini"));
        assert!(has_api_key(&vault_file, "deepseek"));
        assert!(!has_api_key(&vault_file, "groq"));

        assert_eq!(
            get_api_key(&vault_file, "gemini").unwrap().as_deref(),
            Some(secret_gemini)
        );
        assert_eq!(
            get_api_key(&vault_file, "deepseek").unwrap().as_deref(),
            Some(secret_deepseek)
        );

        clear_api_key(&vault_file, Some("gemini")).unwrap();
        assert!(!has_api_key(&vault_file, "gemini"));
        assert!(has_api_key(&vault_file, "deepseek"));

        clear_api_key(&vault_file, None).unwrap();
        assert!(!vault_file.exists());
        let _ = std::fs::remove_dir_all(&tmp_dir);
    }
}
