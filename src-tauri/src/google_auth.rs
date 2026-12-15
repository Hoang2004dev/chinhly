use serde::{Deserialize, Serialize};

#[cfg_attr(not(feature = "desktop"), allow(dead_code))]
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct AuthStatus {
    pub configured: bool,
    pub signed_in: bool,
    pub email: Option<String>,
}

#[cfg(feature = "desktop")]
mod service_account {
    use super::*;
    use base64::{
        engine::general_purpose::{STANDARD, URL_SAFE_NO_PAD},
        Engine as _,
    };
    use ring::{
        rand::SystemRandom,
        signature::{RsaKeyPair, RSA_PKCS1_SHA256},
    };
    use sha2::{Digest, Sha256};
    use std::{
        fs,
        io::Write,
        path::PathBuf,
        sync::Mutex,
        time::{Duration, SystemTime, UNIX_EPOCH},
    };

    const TOKEN_URL: &str = "https://oauth2.googleapis.com/token";
    const SCOPE: &str = "https://www.googleapis.com/auth/spreadsheets https://www.googleapis.com/auth/drive.metadata.readonly";
    const SHEETS_ONLY_SCOPE: &str = "https://www.googleapis.com/auth/spreadsheets";

    #[derive(Deserialize)]
    struct Credentials {
        #[serde(rename = "type")]
        kind: String,
        client_email: String,
        private_key: String,
    }

    impl Credentials {
        fn parse(raw: &str) -> Result<Self, String> {
            let credentials: Self = serde_json::from_str(raw.trim_start_matches('\u{feff}'))
                .map_err(|_| {
                    "AUTH: JSON service account không hợp lệ hoặc thiếu thông tin.".to_string()
                })?;
            if credentials.kind != "service_account"
                || credentials.client_email.trim().is_empty()
                || credentials.private_key.trim().is_empty()
            {
                return Err(
                    "AUTH: JSON cần type=service_account, client_email và private_key hợp lệ."
                        .into(),
                );
            }
            credentials.key_pair()?;
            Ok(credentials)
        }

        fn key_pair(&self) -> Result<RsaKeyPair, String> {
            let pem = self.private_key.trim();
            let base64 = pem
                .strip_prefix("-----BEGIN PRIVATE KEY-----")
                .and_then(|s| s.strip_suffix("-----END PRIVATE KEY-----"))
                .ok_or_else(|| {
                    "AUTH: private_key phải là khóa PKCS#8 PEM của service account.".to_string()
                })?;
            let der = STANDARD
                .decode(
                    base64
                        .chars()
                        .filter(|c| !c.is_whitespace())
                        .collect::<String>(),
                )
                .map_err(|_| "AUTH: private_key trong JSON không hợp lệ.".to_string())?;
            RsaKeyPair::from_pkcs8(&der)
                .map_err(|_| "AUTH: private_key trong JSON không hợp lệ.".into())
        }

        fn assertion(&self, now: u64, scope: &str) -> Result<String, String> {
            let header = URL_SAFE_NO_PAD.encode(br#"{"alg":"RS256","typ":"JWT"}"#);
            let claims = serde_json::json!({"iss": self.client_email, "scope": scope, "aud": TOKEN_URL, "iat": now, "exp": now + 3600});
            let payload = URL_SAFE_NO_PAD.encode(
                serde_json::to_vec(&claims).map_err(|_| "AUTH: Không tạo được yêu cầu token.")?,
            );
            let message = format!("{header}.{payload}");
            let key = self.key_pair()?;
            let mut signature = vec![0; key.public().modulus_len()];
            key.sign(
                &RSA_PKCS1_SHA256,
                &SystemRandom::new(),
                message.as_bytes(),
                &mut signature,
            )
            .map_err(|_| "AUTH: Không ký được yêu cầu token service account.".to_string())?;
            Ok(format!("{message}.{}", URL_SAFE_NO_PAD.encode(signature)))
        }
    }

    fn now_unix() -> u64 {
        SystemTime::now()
            .duration_since(UNIX_EPOCH)
            .map(|d| d.as_secs())
            .unwrap_or(0)
    }

    struct CachedToken {
        access_token: String,
        expires_at: u64,
        credential_hash: [u8; 32],
    }
    pub struct GoogleAuthManager {
        credentials_path: PathBuf,
        token: Mutex<Option<CachedToken>>,
        drive_scope_fallback: std::sync::atomic::AtomicBool,
        http: reqwest::Client,
    }

    impl GoogleAuthManager {
        pub fn new(credentials_path: PathBuf) -> Self {
            Self {
                credentials_path,
                token: Mutex::new(None),
                drive_scope_fallback: std::sync::atomic::AtomicBool::new(false),
                http: reqwest::Client::builder()
                    .timeout(Duration::from_secs(20))
                    .build()
                    .expect("Không khởi tạo được HTTP client"),
            }
        }

        fn credentials(&self) -> Result<Option<Credentials>, String> {
            let raw = match fs::read_to_string(&self.credentials_path) {
                Ok(raw) => raw,
                Err(e) if e.kind() == std::io::ErrorKind::NotFound => return Ok(None),
                Err(e) => {
                    return Err(format!(
                        "AUTH: Không đọc được tệp {}: {e}",
                        self.credentials_path.display()
                    ))
                }
            };
            Credentials::parse(&raw).map(Some)
        }

        pub fn status(&self) -> Result<AuthStatus, String> {
            let credentials = self.credentials()?;
            Ok(AuthStatus {
                configured: credentials.is_some(),
                signed_in: credentials.is_some(),
                email: credentials.map(|c| c.client_email),
            })
        }

        pub fn save_config(&self, raw: &str) -> Result<AuthStatus, String> {
            let raw = raw.trim_start_matches('\u{feff}').trim();
            let credentials = Credentials::parse(raw)?;
            let parent = self
                .credentials_path
                .parent()
                .ok_or("AUTH: Đường dẫn lưu cấu hình không hợp lệ.")?;
            let mut file = tempfile::NamedTempFile::new_in(parent).map_err(|e| {
                format!(
                    "AUTH: Không tạo được tệp cấu hình tại {}: {e}",
                    parent.display()
                )
            })?;
            file.write_all(raw.as_bytes())
                .and_then(|_| file.flush())
                .and_then(|_| file.as_file().sync_all())
                .map_err(|e| format!("AUTH: Không lưu được tệp cấu hình: {e}"))?;
            file.persist(&self.credentials_path).map_err(|e| {
                format!(
                    "AUTH: Không lưu được tệp {}: {}",
                    self.credentials_path.display(),
                    e.error
                )
            })?;
            self.drive_scope_fallback
                .store(false, std::sync::atomic::Ordering::Relaxed);
            Ok(AuthStatus {
                configured: true,
                signed_in: true,
                email: Some(credentials.client_email),
            })
        }

        pub async fn valid_access_token(&self, force_refresh: bool) -> Result<String, String> {
            // Re-read credentials on every request so replacing the key takes effect without a restart.
            let credentials = self.credentials()?.ok_or_else(|| {
                "AUTH: Chưa cấu hình tài khoản dịch vụ Google Sheets.".to_string()
            })?;
            let mut hash = Sha256::new();
            hash.update(credentials.client_email.as_bytes());
            hash.update([0]);
            hash.update(credentials.private_key.as_bytes());
            let credential_hash: [u8; 32] = hash.finalize().into();
            if !force_refresh {
                let guard = self
                    .token
                    .lock()
                    .map_err(|_| "AUTH: Phiên xác thực đang bận.")?;
                if let Some(token) = guard.as_ref() {
                    if token.credential_hash == credential_hash
                        && now_unix().saturating_add(60) < token.expires_at
                    {
                        return Ok(token.access_token.clone());
                    }
                }
            }
            let mut scope = if self
                .drive_scope_fallback
                .load(std::sync::atomic::Ordering::Relaxed)
            {
                SHEETS_ONLY_SCOPE
            } else {
                SCOPE
            };
            let (access_token, expires_in) = loop {
                let assertion = credentials.assertion(now_unix(), scope)?;
                let body = url::form_urlencoded::Serializer::new(String::new())
                    .append_pair("grant_type", "urn:ietf:params:oauth:grant-type:jwt-bearer")
                    .append_pair("assertion", &assertion)
                    .finish();
                let response = self
                    .http
                    .post(TOKEN_URL)
                    .header("Content-Type", "application/x-www-form-urlencoded")
                    .body(body)
                    .send()
                    .await
                    .map_err(|e| format!("NETWORK: Không kết nối được máy chủ xác thực Google: {e}"))?;
                let success = response.status().is_success();
                let json: serde_json::Value = response
                    .json()
                    .await
                    .map_err(|_| "AUTH: Phản hồi token Google không hợp lệ.")?;
                if !success {
                    let error = json
                        .get("error")
                        .and_then(serde_json::Value::as_str)
                        .unwrap_or("unknown_error");
                    if error == "invalid_scope" && scope != SHEETS_ONLY_SCOPE {
                        self.drive_scope_fallback
                            .store(true, std::sync::atomic::Ordering::Relaxed);
                        scope = SHEETS_ONLY_SCOPE;
                        continue;
                    }
                    return Err(format!(
                        "AUTH: Google từ chối xác thực service account ({error})."
                    ));
                }
                let access_token = json
                    .get("access_token")
                    .and_then(serde_json::Value::as_str)
                    .filter(|s| !s.is_empty())
                    .ok_or("AUTH: Google không trả về access_token.")?
                    .to_string();
                let expires_in = json
                    .get("expires_in")
                    .and_then(serde_json::Value::as_u64)
                    .unwrap_or(3600);
                break (access_token, expires_in);
            };
            let mut guard = self
                .token
                .lock()
                .map_err(|_| "AUTH: Phiên xác thực đang bận.")?;
            *guard = Some(CachedToken {
                access_token: access_token.clone(),
                expires_at: now_unix().saturating_add(expires_in),
                credential_hash,
            });
            Ok(access_token)
        }
    }

    #[cfg(test)]
    mod tests {
        use super::*;
        // Public test fixture generated solely for verifying JWT signing; it is not a Google credential.
        #[test]
        fn signs_service_account_jwt_with_expected_claims() {
            use ring::signature::{KeyPair, UnparsedPublicKey, RSA_PKCS1_2048_8192_SHA256};
            let credentials = Credentials {
                kind: "service_account".into(),
                client_email: "fixture@example.invalid".into(),
                private_key: r#"-----BEGIN PRIVATE KEY-----
MIIEvgIBADANBgkqhkiG9w0BAQEFAASCBKgwggSkAgEAAoIBAQDPifOTSWazEqHW
8p0eYqE67p8rheRa0gkE94xUDx6F5EEwHZu/u2xCgk/Wk4fAgjI8DirfiNwhEOAz
ii7DKOsQqzn0aIVTagAGbVan+vMRtWc1HMMALFY67UQ1QkD+vlbG0g+TqTZkx2Lf
Jcql52XQaXpyLlTtXsXA8vsaudDpAzQDI2eZPpyQMYe77/C+wI7Id2iGoBmPoacN
8/nrue+y2tCr8AzYkf+n/vMWGpIbC1L+PHI9rcN3y+1GyFdswMuc2wXp+A6itinh
0JINxwpDBLi/SRhllgLn1CdBfN9XGYfpXi94Rzhh5uHhd2xvmP6GxpYh9/xJilfV
VcrSHklLAgMBAAECggEAUIGsfXmPP67eHeIeRc+vyIsRLpJxSzPHsOgQRPlad0jc
arxJkx4yuDgRnWS8V9aJgxdh1TWjYqZHumaDjkwcp2osgJ1c/scTPGsEnwPvb3Kl
lwpRsIsCZjhs6ZYKXWdbhSOuTDLrOTvJJFPmIOY67hZEm+9SHYRShO8crjjfi8tx
9G07Rk+39z8KUw0iBaVXCyhk6q+UrvD+hUcXJ2Om3V71SfMt1SVo0Otg/KIbvO/c
OIuQsC7cr/U/hStpnDFXScaBPznHDs/dLfIQ96YNK4L2jziiTw60aZggs6Z831iI
9ZHzc6ZCh+0JmdVkbRz+Ss1jEa11fAMa5958LbQJcQKBgQDpxmqV5DW9lmUcmBrI
r0YyP3ZZ27BZf6ZsCCddik7RM2Gj85EgMewwJ3i93akGInEKBs7xwD2Np2+svuQE
jhDeYKiQ/GoJ3AZAwQ2sYivpMJmOF7gNHjqy2BIH4S/skhaYKknG7OJQZUPfA/k0
XO6ut1/4IrkpqnH1rgBBYkvz8QKBgQDjRQCj37sS5Wg1PtCuAaNt59eiZCQDkLO8
NziHocLyD0HN3lMDljTOsrxGETIJpu4vZ70U03WRk7NOTqK0uOfeqbaofPa/ORTC
jrTHtyp63ShyxIkWrk4sA3zhJuaUC2FbrwoWKtZqmwyoj3O2rkKJxiuIp0Zxp4hp
Nn2EwzPc+wKBgQCnHgKf+K46Q8Mwd8Pd5v6leRygDB67PDe6TvHlOrQxdSu9yqba
fxW7Ltxvzn/ANOreIhPaWnUmSKXatfPHFdAVSL/4NZmQRsvpipi9vMhrQSTkoSwf
pJaNt0zceSyLT7v7N2/aVwlKM7obOXny5uRx3gErH5eCo6gn2yWvmBd34QKBgQDN
pPFoVxiqh4RcsaMX4Iml+GQJH/3qb/QCuiDfsYJ5j06m3qZVF4RfCCIOcJ7LVw4t
PPw9rP20JWbY05SsXKgKtZx/JtwKubbMOV7hXB8HH7jq6GV3bW90qg9El/OKQCXv
VRqWZlqwCe5RU8SLp3Czw+o+c8XtL3/iXBkFmbADIwKBgGNI6omJL6RJr5XvTxmB
0OnrkCH7pi0qiAZ6qABKgkLBuZJtOtX9w4NFdjb1AC+ogI+VD+DdcKadCYzEJujE
EmnCbwfu+hP+0JLokD0frkEoVgOVCp8CxsnOfMo8A+YKutyWV2gzn3TdlXCCmn4D
1s6jL8wurVdXOxpSZgE7fPBq
-----END PRIVATE KEY-----"#
                    .into(),
            };
            let assertion = credentials.assertion(1_700_000_000, SCOPE).unwrap();
            let parts: Vec<&str> = assertion.split('.').collect();
            assert_eq!(parts.len(), 3);
            let claims: serde_json::Value =
                serde_json::from_slice(&URL_SAFE_NO_PAD.decode(parts[1]).unwrap()).unwrap();
            assert_eq!(claims["iss"], "fixture@example.invalid");
            assert_eq!(claims["scope"], SCOPE);
            assert_eq!(claims["aud"], TOKEN_URL);
            assert_eq!(claims["iat"], 1_700_000_000u64);
            assert_eq!(claims["exp"], 1_700_003_600u64);
            let key = credentials.key_pair().unwrap();
            UnparsedPublicKey::new(&RSA_PKCS1_2048_8192_SHA256, key.public_key().as_ref())
                .verify(
                    format!("{}.{}", parts[0], parts[1]).as_bytes(),
                    &URL_SAFE_NO_PAD.decode(parts[2]).unwrap(),
                )
                .unwrap();

            let dir = tempfile::tempdir().unwrap();
            let path = dir.path().join("google-sheet.json");
            let manager = GoogleAuthManager::new(path.clone());
            assert!(!manager.status().unwrap().configured);
            let mut config = serde_json::json!({
                "type": "service_account", "client_email": credentials.client_email,
                "private_key": credentials.private_key, "project_id": "test-project"
            });
            let raw = serde_json::to_string(&config).unwrap();
            assert_eq!(
                manager.save_config(&raw).unwrap().email.as_deref(),
                Some("fixture@example.invalid")
            );
            assert_eq!(fs::read_to_string(&path).unwrap(), raw);
            assert_eq!(
                GoogleAuthManager::new(path.clone())
                    .status()
                    .unwrap()
                    .email
                    .as_deref(),
                Some("fixture@example.invalid")
            );
            config["client_email"] = "another@example.invalid".into();
            let replacement = serde_json::to_string(&config).unwrap();
            manager.save_config(&replacement).unwrap();
            assert_eq!(
                manager.status().unwrap().email.as_deref(),
                Some("another@example.invalid")
            );
            assert!(manager.save_config("{invalid").is_err());
            assert_eq!(fs::read_to_string(path).unwrap(), replacement);
        }

        #[test]
        fn rejects_oauth_and_invalid_service_account_keys() {
            assert!(Credentials::parse(r#"{"installed":{"client_id":"id"}}"#).is_err());
            assert!(Credentials::parse(
                r#"{"type":"service_account","client_email":"","private_key":""}"#
            )
            .is_err());
            assert!(Credentials::parse(r#"{"type":"service_account","client_email":"a@example.com","private_key":"invalid"}"#).is_err());
        }
    }
}

#[cfg(feature = "desktop")]
pub use service_account::GoogleAuthManager;
