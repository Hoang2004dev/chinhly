use base64::{engine::general_purpose::URL_SAFE_NO_PAD, Engine as _};
use serde::{Deserialize, Serialize};
use serde_json::Value;
use sha2::{Digest, Sha256};

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct OAuthConfig {
    pub client_id: String,
    pub client_secret: String,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct AuthStatus {
    pub configured: bool,
    pub signed_in: bool,
    pub email: Option<String>,
}

pub fn parse_oauth_config_input(
    raw_json_or_id: &str,
    secret_opt: Option<&str>,
) -> Result<OAuthConfig, String> {
    let trimmed = raw_json_or_id.trim_start_matches('\u{feff}').trim();
    if trimmed.is_empty() {
        return Err("Hãy dán nội dung file JSON OAuth hoặc nhập Client ID.".into());
    }

    if trimmed.starts_with('{') {
        let val: Value = serde_json::from_str(trimmed)
            .map_err(|_| "Nội dung JSON cấu hình Google Cloud không hợp lệ.".to_string())?;
        let node = val
            .get("installed")
            .or_else(|| val.get("web"))
            .unwrap_or(&val);
        let client_id = node
            .get("client_id")
            .or_else(|| node.get("clientId"))
            .and_then(Value::as_str)
            .map(str::trim)
            .filter(|s| !s.is_empty())
            .ok_or_else(|| "File JSON thiếu trường client_id.".to_string())?
            .to_string();
        let client_secret = node
            .get("client_secret")
            .or_else(|| node.get("clientSecret"))
            .and_then(Value::as_str)
            .map(str::trim)
            .filter(|s| !s.is_empty())
            .ok_or_else(|| "File JSON thiếu trường client_secret.".to_string())?
            .to_string();
        return Ok(OAuthConfig {
            client_id,
            client_secret,
        });
    }

    let client_secret = secret_opt
        .map(str::trim)
        .filter(|s| !s.is_empty())
        .ok_or_else(|| "Hãy nhập đầy đủ cả Client ID và Client Secret.".to_string())?
        .to_string();

    Ok(OAuthConfig {
        client_id: trimmed.to_string(),
        client_secret,
    })
}

pub fn pkce_challenge(verifier: &str) -> String {
    let digest = Sha256::digest(verifier.as_bytes());
    URL_SAFE_NO_PAD.encode(digest)
}

pub fn parse_oauth_callback_request(
    request_line: &str,
) -> (Option<String>, Option<String>, Option<String>) {
    let path = request_line
        .lines()
        .next()
        .and_then(|line| line.split_whitespace().nth(1))
        .unwrap_or_default();
    let full = format!("http://127.0.0.1{path}");
    let Ok(parsed) = url::Url::parse(&full) else {
        return (None, None, None);
    };
    let mut code = None;
    let mut state = None;
    let mut error = None;
    for (k, v) in parsed.query_pairs() {
        match k.as_ref() {
            "code" => code = Some(v.into_owned()),
            "state" => state = Some(v.into_owned()),
            "error" => error = Some(v.into_owned()),
            _ => {}
        }
    }
    (code, state, error)
}

#[cfg(feature = "desktop")]
mod desktop_auth {
    use super::*;
    use std::{
        fs::{self, File},
        io::{Read, Write},
        net::TcpListener,
        path::{Path, PathBuf},
        sync::Mutex,
        time::{Duration, Instant, SystemTime, UNIX_EPOCH},
    };
    use tempfile::NamedTempFile;
    use uuid::Uuid;

    const GOOGLE_AUTH_URL: &str = "https://accounts.google.com/o/oauth2/v2/auth";
    const GOOGLE_TOKEN_URL: &str = "https://oauth2.googleapis.com/token";
    const GOOGLE_USERINFO_URL: &str = "https://www.googleapis.com/oauth2/v2/userinfo";
    const GOOGLE_SCOPES: &str =
        "https://www.googleapis.com/auth/spreadsheets https://www.googleapis.com/auth/userinfo.email";

    #[derive(Debug, Clone, Serialize, Deserialize)]
    #[serde(rename_all = "camelCase")]
    struct StoredToken {
        refresh_token: String,
        access_token: String,
        expires_at: u64,
        email: Option<String>,
    }

    fn now_unix() -> u64 {
        SystemTime::now()
            .duration_since(UNIX_EPOCH)
            .map(|d| d.as_secs())
            .unwrap_or(0)
    }

    fn write_json_atomic<T: Serialize>(path: &Path, value: &T) -> Result<(), String> {
        let parent = path
            .parent()
            .ok_or_else(|| "Thư mục lưu cấu hình không hợp lệ.".to_string())?;
        fs::create_dir_all(parent).map_err(|e| format!("Không tạo được thư mục cài đặt: {e}"))?;
        let mut staged =
            NamedTempFile::new_in(parent).map_err(|e| format!("Không tạo được tệp tạm: {e}"))?;
        serde_json::to_writer(&mut staged, value)
            .map_err(|e| format!("Lỗi ghi dữ liệu JSON: {e}"))?;
        staged.flush().map_err(|e| format!("Lỗi đồng bộ tệp: {e}"))?;
        staged
            .as_file()
            .sync_all()
            .map_err(|e| format!("Lỗi ghi đĩa: {e}"))?;
        staged
            .persist(path)
            .map_err(|e| format!("Không lưu được tệp cấu hình: {}", e.error))?;
        Ok(())
    }

    fn read_json_optional<T: for<'de> Deserialize<'de>>(path: &Path) -> Result<Option<T>, String> {
        match File::open(path) {
            Ok(file) => serde_json::from_reader(file)
                .map(Some)
                .map_err(|e| format!("Tệp cấu hình Google bị hỏng: {e}")),
            Err(e) if e.kind() == std::io::ErrorKind::NotFound => Ok(None),
            Err(e) => Err(format!("Không đọc được cấu hình Google: {e}")),
        }
    }

    fn encode_form(pairs: &[(&str, &str)]) -> String {
        let mut ser = url::form_urlencoded::Serializer::new(String::new());
        for (k, v) in pairs {
            ser.append_pair(k, v);
        }
        ser.finish()
    }

    fn open_in_browser(auth_url: &str) -> Result<(), String> {
        #[cfg(target_os = "windows")]
        {
            std::process::Command::new("rundll32")
                .args(["url.dll,FileProtocolHandler", auth_url])
                .spawn()
                .map_err(|e| format!("Không mở được trình duyệt đăng nhập Google: {e}"))?;
            return Ok(());
        }
        #[cfg(not(target_os = "windows"))]
        {
            let _ = auth_url;
            Err("Mở trình duyệt đăng nhập chỉ hỗ trợ trên Windows.".into())
        }
    }

    fn generate_random_secret() -> String {
        format!("{}{}", Uuid::new_v4().simple(), Uuid::new_v4().simple())
    }

    pub struct GoogleAuthManager {
        config_path: PathBuf,
        token_path: PathBuf,
        lock: Mutex<()>,
        http: reqwest::Client,
    }

    impl GoogleAuthManager {
        pub fn new(app_data_dir: PathBuf) -> Self {
            let http = reqwest::Client::builder()
                .timeout(Duration::from_secs(20))
                .build()
                .expect("Không khởi tạo được HTTP client");
            Self {
                config_path: app_data_dir.join("google-oauth-config.json"),
                token_path: app_data_dir.join("google-token.json"),
                lock: Mutex::new(()),
                http,
            }
        }

        fn read_config(&self) -> Result<Option<OAuthConfig>, String> {
            let _guard = self.lock.lock().map_err(|_| "Phiên xác thực đang bận.")?;
            read_json_optional(&self.config_path)
        }

        fn read_token(&self) -> Result<Option<StoredToken>, String> {
            let _guard = self.lock.lock().map_err(|_| "Phiên xác thực đang bận.")?;
            read_json_optional(&self.token_path)
        }

        fn save_token(&self, token: &StoredToken) -> Result<(), String> {
            let _guard = self.lock.lock().map_err(|_| "Phiên xác thực đang bận.")?;
            write_json_atomic(&self.token_path, token)
        }

        fn clear_token(&self) -> Result<(), String> {
            let _guard = self.lock.lock().map_err(|_| "Phiên xác thực đang bận.")?;
            match fs::remove_file(&self.token_path) {
                Ok(()) => Ok(()),
                Err(e) if e.kind() == std::io::ErrorKind::NotFound => Ok(()),
                Err(e) => Err(format!("Không xóa được phiên đăng nhập Google: {e}")),
            }
        }

        pub fn status(&self) -> Result<AuthStatus, String> {
            let configured = self.read_config()?.is_some();
            let token = self.read_token().ok().flatten();
            Ok(AuthStatus {
                configured,
                signed_in: token.is_some(),
                email: token.and_then(|t| t.email),
            })
        }

        pub fn save_config(
            &self,
            raw_json_or_id: &str,
            secret_opt: Option<&str>,
        ) -> Result<AuthStatus, String> {
            let cfg = parse_oauth_config_input(raw_json_or_id, secret_opt)?;
            {
                let _guard = self.lock.lock().map_err(|_| "Phiên xác thực đang bận.")?;
                write_json_atomic(&self.config_path, &cfg)?;
            }
            self.status()
        }

        pub fn sign_out(&self) -> Result<AuthStatus, String> {
            self.clear_token()?;
            self.status()
        }

        pub async fn sign_in(&self) -> Result<AuthStatus, String> {
            let cfg = self
                .read_config()?
                .ok_or_else(|| "Chưa cấu hình mã kết nối Google Cloud (OAuth Desktop).".to_string())?;

            let listener = TcpListener::bind("127.0.0.1:0")
                .map_err(|e| format!("Không mở được cổng cục bộ để nhận đăng nhập Google: {e}"))?;
            let port = listener
                .local_addr()
                .map_err(|e| format!("Không đọc được cổng cục bộ: {e}"))?
                .port();
            listener
                .set_nonblocking(true)
                .map_err(|e| format!("Lỗi cấu hình cổng nhận đăng nhập: {e}"))?;

            let redirect_uri = format!("http://127.0.0.1:{port}/callback");
            let state = generate_random_secret();
            let verifier = generate_random_secret();
            let challenge = pkce_challenge(&verifier);

            let mut auth_url = url::Url::parse(GOOGLE_AUTH_URL)
                .map_err(|e| format!("Lỗi tạo đường dẫn đăng nhập Google: {e}"))?;
            auth_url
                .query_pairs_mut()
                .append_pair("client_id", &cfg.client_id)
                .append_pair("redirect_uri", &redirect_uri)
                .append_pair("response_type", "code")
                .append_pair("scope", GOOGLE_SCOPES)
                .append_pair("access_type", "offline")
                .append_pair("prompt", "consent")
                .append_pair("code_challenge", &challenge)
                .append_pair("code_challenge_method", "S256")
                .append_pair("state", &state);

            open_in_browser(auth_url.as_str())?;

            let expected_state = state.clone();
            let code = tauri::async_runtime::spawn_blocking(move || -> Result<String, String> {
                let deadline = Instant::now() + Duration::from_secs(180);
                loop {
                    match listener.accept() {
                        Ok((mut stream, _)) => {
                            // Winsock inherits nonblocking mode from the listener; switch back to blocking before reading.
                            let _ = stream.set_nonblocking(false);
                            let _ = stream.set_read_timeout(Some(Duration::from_secs(5)));
                            let mut buf = [0u8; 8192];
                            let n = stream.read(&mut buf).unwrap_or(0);
                            if n == 0 {
                                continue;
                            }
                            let req = String::from_utf8_lossy(&buf[..n]);
                            let req_path = req
                                .lines()
                                .next()
                                .and_then(|line| line.split_whitespace().nth(1))
                                .unwrap_or_default();
                            if !req_path.starts_with("/callback") {
                                let _ = stream.write_all(
                                    b"HTTP/1.1 404 Not Found\r\nContent-Length: 0\r\nConnection: close\r\n\r\n",
                                );
                                let _ = stream.flush();
                                continue;
                            }
                            let (cb_code, cb_state, cb_err) = parse_oauth_callback_request(&req);
                            let (ok, html) = if let Some(err) = cb_err {
                                (
                                    Err(format!("Đăng nhập Google bị hủy hoặc từ chối ({err}).")),
                                    "<h2>Đăng nhập không thành công</h2><p>Bạn có thể đóng tab này và quay lại ứng dụng.</p>",
                                )
                            } else if cb_state.as_deref() != Some(expected_state.as_str()) {
                                (
                                    Err("Mã xác thực trạng thái (state) không khớp.".into()),
                                    "<h2>Xác thực không hợp lệ</h2><p>Vui lòng thử đăng nhập lại từ ứng dụng.</p>",
                                )
                            } else if let Some(c) = cb_code {
                                (
                                    Ok(c),
                                    "<h2>Đăng nhập Google thành công</h2><p>Bạn có thể đóng tab này và quay lại ứng dụng Đối chiếu Excel · PDF.</p>",
                                )
                            } else {
                                (
                                    Err("Không nhận được mã xác thực từ Google.".into()),
                                    "<h2>Thiếu mã xác thực</h2><p>Vui lòng thử đăng nhập lại từ ứng dụng.</p>",
                                )
                            };
                            let body = format!(
                                "<!doctype html><meta charset=\"utf-8\"><body style=\"font-family:Segoe UI,sans-serif;padding:32px;color:#1f2d3a\">{html}</body>"
                            );
                            let resp = format!(
                                "HTTP/1.1 200 OK\r\nContent-Type: text/html; charset=utf-8\r\nContent-Length: {}\r\nConnection: close\r\n\r\n{}",
                                body.len(),
                                body
                            );
                            let _ = stream.write_all(resp.as_bytes());
                            let _ = stream.flush();
                            return ok;
                        }
                        Err(e) if e.kind() == std::io::ErrorKind::WouldBlock => {
                            if Instant::now() >= deadline {
                                return Err(
                                    "Hết thời gian chờ đăng nhập Google (3 phút). Hãy thử lại."
                                        .into(),
                                );
                            }
                            std::thread::sleep(Duration::from_millis(100));
                        }
                        Err(e) => {
                            return Err(format!("Lỗi chờ phản hồi đăng nhập Google: {e}"));
                        }
                    }
                }
            })
            .await
            .map_err(|e| format!("Lỗi tác vụ đăng nhập Google: {e}"))??;

            let form_body = encode_form(&[
                ("code", code.as_str()),
                ("client_id", cfg.client_id.as_str()),
                ("client_secret", cfg.client_secret.as_str()),
                ("redirect_uri", redirect_uri.as_str()),
                ("grant_type", "authorization_code"),
                ("code_verifier", verifier.as_str()),
            ]);
            let resp = self
                .http
                .post(GOOGLE_TOKEN_URL)
                .header("Content-Type", "application/x-www-form-urlencoded")
                .body(form_body)
                .send()
                .await
                .map_err(|e| format!("Không kết nối được tới máy chủ xác thực Google: {e}"))?;

            let status = resp.status();
            let body: Value = resp
                .json()
                .await
                .map_err(|e| format!("Phản hồi token Google không hợp lệ: {e}"))?;
            if !status.is_success() {
                let msg = body
                    .get("error_description")
                    .or_else(|| body.get("error"))
                    .and_then(Value::as_str)
                    .unwrap_or("Không đổi được mã đăng nhập Google.");
                return Err(format!("Đăng nhập Google thất bại: {msg}"));
            }

            let access_token = body
                .get("access_token")
                .and_then(Value::as_str)
                .filter(|s| !s.is_empty())
                .ok_or_else(|| "Google không trả về access_token.".to_string())?
                .to_string();
            let refresh_token = body
                .get("refresh_token")
                .and_then(Value::as_str)
                .filter(|s| !s.is_empty())
                .ok_or_else(|| {
                    "Google không trả về refresh_token. Hãy thử đăng nhập lại và chấp nhận quyền truy cập."
                        .to_string()
                })?
                .to_string();
            let expires_in = body
                .get("expires_in")
                .and_then(Value::as_u64)
                .unwrap_or(3600);

            let email = self.fetch_email(&access_token).await;
            let token = StoredToken {
                refresh_token,
                access_token,
                expires_at: now_unix().saturating_add(expires_in),
                email,
            };
            self.save_token(&token)?;
            self.status()
        }

        async fn fetch_email(&self, access_token: &str) -> Option<String> {
            let resp = self
                .http
                .get(GOOGLE_USERINFO_URL)
                .bearer_auth(access_token)
                .send()
                .await
                .ok()?;
            if !resp.status().is_success() {
                return None;
            }
            let json: Value = resp.json().await.ok()?;
            json.get("email").and_then(Value::as_str).map(ToOwned::to_owned)
        }

        pub async fn valid_access_token(&self, force_refresh: bool) -> Result<String, String> {
            let token = self
                .read_token()?
                .ok_or_else(|| "AUTH: Chưa đăng nhập tài khoản Google.".to_string())?;
            if !force_refresh && now_unix().saturating_add(60) < token.expires_at {
                return Ok(token.access_token);
            }
            let cfg = self
                .read_config()?
                .ok_or_else(|| "AUTH: Thiếu cấu hình Google Cloud OAuth.".to_string())?;
            let refresh_body = encode_form(&[
                ("client_id", cfg.client_id.as_str()),
                ("client_secret", cfg.client_secret.as_str()),
                ("refresh_token", token.refresh_token.as_str()),
                ("grant_type", "refresh_token"),
            ]);
            let resp = self
                .http
                .post(GOOGLE_TOKEN_URL)
                .header("Content-Type", "application/x-www-form-urlencoded")
                .body(refresh_body)
                .send()
                .await
                .map_err(|e| format!("NETWORK: Không làm mới được phiên Google ({e})."))?;

            let status = resp.status();
            let body: Value = resp
                .json()
                .await
                .map_err(|e| format!("NETWORK: Phản hồi làm mới phiên Google không hợp lệ ({e})."))?;
            if !status.is_success() {
                let err_code = body.get("error").and_then(Value::as_str).unwrap_or("");
                if err_code == "invalid_grant" || err_code == "unauthorized_client" {
                    let _ = self.clear_token();
                    return Err("AUTH: Phiên đăng nhập Google đã hết hạn hoặc bị thu hồi. Hãy đăng nhập lại.".into());
                }
                let msg = body
                    .get("error_description")
                    .and_then(Value::as_str)
                    .unwrap_or(err_code);
                return Err(format!("AUTH: Không làm mới được phiên Google: {msg}"));
            }

            let access_token = body
                .get("access_token")
                .and_then(Value::as_str)
                .filter(|s| !s.is_empty())
                .ok_or_else(|| "AUTH: Google không trả về access_token mới.".to_string())?
                .to_string();
            let expires_in = body
                .get("expires_in")
                .and_then(Value::as_u64)
                .unwrap_or(3600);
            let updated = StoredToken {
                refresh_token: token.refresh_token,
                access_token: access_token.clone(),
                expires_at: now_unix().saturating_add(expires_in),
                email: token.email,
            };
            self.save_token(&updated)?;
            Ok(access_token)
        }
    }
}

#[cfg(feature = "desktop")]
pub use desktop_auth::GoogleAuthManager;

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn parses_google_cloud_desktop_json_and_direct_fields() {
        let desktop_json = r#"{"installed":{"client_id":"123.apps.googleusercontent.com","client_secret":"sec-456"}}"#;
        let cfg = parse_oauth_config_input(desktop_json, None).unwrap();
        assert_eq!(cfg.client_id, "123.apps.googleusercontent.com");
        assert_eq!(cfg.client_secret, "sec-456");

        let direct_json = r#"{"clientId":"abc","clientSecret":"xyz"}"#;
        let cfg2 = parse_oauth_config_input(direct_json, None).unwrap();
        assert_eq!(cfg2.client_id, "abc");
        assert_eq!(cfg2.client_secret, "xyz");

        let manual = parse_oauth_config_input("id-1", Some("secret-1")).unwrap();
        assert_eq!(manual.client_id, "id-1");
        assert_eq!(manual.client_secret, "secret-1");

        assert!(parse_oauth_config_input("id-only", None).is_err());
        assert!(parse_oauth_config_input("{bad json", None).is_err());
    }

    #[test]
    fn computes_rfc7636_pkce_s256_challenge() {
        assert_eq!(
            pkce_challenge("dBjftJeZ4CVP-mB92K27uhbUJU1p1r_wW1gFWFOEjXk"),
            "E9Melhoa2OwvFrEMTJguCHaoeK1t8URWbuGJSstw-cM"
        );
    }

    #[test]
    fn parses_oauth_loopback_callback_query() {
        let (code, state, err) = parse_oauth_callback_request(
            "GET /callback?code=abc123&state=xyz789 HTTP/1.1\r\nHost: 127.0.0.1\r\n",
        );
        assert_eq!(code.as_deref(), Some("abc123"));
        assert_eq!(state.as_deref(), Some("xyz789"));
        assert_eq!(err, None);

        let (code2, _, err2) =
            parse_oauth_callback_request("GET /callback?error=access_denied HTTP/1.1\r\n");
        assert_eq!(code2, None);
        assert_eq!(err2.as_deref(), Some("access_denied"));
    }
}
