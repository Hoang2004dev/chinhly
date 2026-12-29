use serde::{Deserialize, Serialize};

#[cfg_attr(not(feature = "desktop"), allow(dead_code))]
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct AuthStatus {
    pub configured: bool,
    pub signed_in: bool,
    pub email: Option<String>,
    pub mode: Option<String>,
    pub oauth_configured: bool,
}

#[cfg(feature = "desktop")]
mod service_account {
    use super::*;
    use base64::{
        engine::general_purpose::{STANDARD, URL_SAFE_NO_PAD},
        Engine as _,
    };
    use ring::{
        rand::{SecureRandom, SystemRandom},
        signature::{RsaKeyPair, RSA_PKCS1_SHA256},
    };
    use sha2::{Digest, Sha256};
    use std::{
        collections::HashMap,
        fs,
        io::{Read, Write},
        net::{TcpListener, TcpStream},
        path::{Path, PathBuf},
        process::Command,
        sync::{
            atomic::{AtomicBool, Ordering},
            Arc, Mutex,
        },
        time::{Duration, Instant, SystemTime, UNIX_EPOCH},
    };

    const TOKEN_URL: &str = "https://oauth2.googleapis.com/token";
    const DEFAULT_AUTH_URL: &str = "https://accounts.google.com/o/oauth2/auth";
    const DEFAULT_REDIRECT_URI: &str = "http://localhost";
    const USERINFO_URL: &str = "https://www.googleapis.com/oauth2/v2/userinfo";
    const SCOPE: &str = "https://www.googleapis.com/auth/spreadsheets https://www.googleapis.com/auth/drive.metadata.readonly";
    const OAUTH_SCOPE: &str = "https://www.googleapis.com/auth/spreadsheets https://www.googleapis.com/auth/drive.metadata.readonly https://www.googleapis.com/auth/userinfo.email openid";
    const SHEETS_ONLY_SCOPE: &str = "https://www.googleapis.com/auth/spreadsheets";
    const OAUTH_CALLBACK_TIMEOUT: Duration = Duration::from_secs(180);
    const OAUTH_CANCELLED: &str = "AUTH: Đã hủy đăng nhập Google.";

    #[derive(Debug, Clone, PartialEq, Eq)]
    struct OAuthClientConfig {
        client_id: String,
        client_secret: String,
        auth_uri: String,
        token_uri: String,
        redirect_uri: String,
    }

    fn parse_dotenv(raw: &str) -> HashMap<String, String> {
        let mut map = HashMap::new();
        for line in raw.trim_start_matches('\u{feff}').lines() {
            let trimmed = line.trim();
            if trimmed.is_empty() || trimmed.starts_with('#') {
                continue;
            }
            let Some((k, v)) = trimmed.split_once('=') else {
                continue;
            };
            let key = k.trim();
            if key.is_empty() {
                continue;
            }
            let mut val = v.trim();
            if val.len() >= 2
                && ((val.starts_with('"') && val.ends_with('"'))
                    || (val.starts_with('\'') && val.ends_with('\'')))
            {
                val = &val[1..val.len() - 1];
            }
            map.insert(key.to_string(), val.to_string());
        }
        map
    }

    fn resolve_env(
        key: &str,
        dotenv: &HashMap<String, String>,
        compiled: Option<&'static str>,
    ) -> Option<String> {
        if let Ok(val) = std::env::var(key) {
            let trimmed = val.trim();
            if !trimmed.is_empty() {
                return Some(trimmed.to_string());
            }
        }
        if let Some(val) = dotenv.get(key) {
            let trimmed = val.trim();
            if !trimmed.is_empty() {
                return Some(trimmed.to_string());
            }
        }
        compiled
            .map(str::trim)
            .filter(|s| !s.is_empty())
            .map(str::to_string)
    }

    impl OAuthClientConfig {
        fn load(env_dir: &Path) -> Option<Self> {
            let dotenv_path = env_dir.join(".env");
            let dotenv = fs::read_to_string(dotenv_path)
                .map(|raw| parse_dotenv(&raw))
                .unwrap_or_default();
            let client_id = resolve_env(
                "GOOGLE_OAUTH_CLIENT_ID",
                &dotenv,
                option_env!("GOOGLE_OAUTH_CLIENT_ID"),
            )?;
            let client_secret = resolve_env(
                "GOOGLE_OAUTH_CLIENT_SECRET",
                &dotenv,
                option_env!("GOOGLE_OAUTH_CLIENT_SECRET"),
            )?;
            let auth_uri = resolve_env(
                "GOOGLE_OAUTH_AUTH_URI",
                &dotenv,
                option_env!("GOOGLE_OAUTH_AUTH_URI"),
            )
            .unwrap_or_else(|| DEFAULT_AUTH_URL.to_string());
            let token_uri = resolve_env(
                "GOOGLE_OAUTH_TOKEN_URI",
                &dotenv,
                option_env!("GOOGLE_OAUTH_TOKEN_URI"),
            )
            .unwrap_or_else(|| TOKEN_URL.to_string());
            let redirect_uri = resolve_env(
                "GOOGLE_OAUTH_REDIRECT_URI",
                &dotenv,
                option_env!("GOOGLE_OAUTH_REDIRECT_URI"),
            )
            .unwrap_or_else(|| DEFAULT_REDIRECT_URI.to_string());
            Some(Self {
                client_id,
                client_secret,
                auth_uri,
                token_uri,
                redirect_uri,
            })
        }
    }

    #[derive(Debug, Clone, Serialize, Deserialize)]
    #[serde(rename_all = "camelCase")]
    struct OAuthSession {
        refresh_token: String,
        email: Option<String>,
        access_token: Option<String>,
        expires_at: u64,
    }

    fn write_file_atomic(path: &Path, content: &[u8]) -> Result<(), String> {
        let parent = path
            .parent()
            .ok_or("AUTH: Đường dẫn lưu cấu hình không hợp lệ.")?;
        fs::create_dir_all(parent).map_err(|e| {
            format!(
                "AUTH: Không tạo được thư mục cấu hình tại {}: {e}",
                parent.display()
            )
        })?;
        let mut file = tempfile::NamedTempFile::new_in(parent).map_err(|e| {
            format!(
                "AUTH: Không tạo được tệp cấu hình tại {}: {e}",
                parent.display()
            )
        })?;
        file.write_all(content)
            .and_then(|_| file.flush())
            .and_then(|_| file.as_file().sync_all())
            .map_err(|e| format!("AUTH: Không lưu được tệp cấu hình: {e}"))?;
        file.persist(path).map_err(|e| {
            format!(
                "AUTH: Không lưu được tệp {}: {}",
                path.display(),
                e.error
            )
        })?;
        Ok(())
    }

    fn random_token(bytes: usize) -> Result<String, String> {
        let mut buf = vec![0u8; bytes];
        SystemRandom::new()
            .fill(&mut buf)
            .map_err(|_| "AUTH: Không tạo được mã bảo mật ngẫu nhiên.".to_string())?;
        Ok(URL_SAFE_NO_PAD.encode(buf))
    }

    fn build_redirect_uri(base: &str, port: u16) -> String {
        let trimmed = base.trim_end_matches('/');
        format!("{trimmed}:{port}")
    }

    fn build_auth_url(
        config: &OAuthClientConfig,
        redirect_uri: &str,
        state: &str,
        code_challenge: &str,
    ) -> Result<String, String> {
        let mut url = url::Url::parse(&config.auth_uri)
            .map_err(|_| "AUTH: GOOGLE_OAUTH_AUTH_URI không hợp lệ.".to_string())?;
        url.query_pairs_mut()
            .append_pair("client_id", &config.client_id)
            .append_pair("redirect_uri", redirect_uri)
            .append_pair("response_type", "code")
            .append_pair("scope", OAUTH_SCOPE)
            .append_pair("state", state)
            .append_pair("code_challenge", code_challenge)
            .append_pair("code_challenge_method", "S256")
            .append_pair("access_type", "offline")
            .append_pair("prompt", "consent");
        Ok(url.into())
    }

    fn extract_email_from_id_token(id_token: &str) -> Option<String> {
        let payload = id_token.split('.').nth(1)?;
        let decoded = URL_SAFE_NO_PAD.decode(payload).ok()?;
        let claims: serde_json::Value = serde_json::from_slice(&decoded).ok()?;
        claims
            .get("email")
            .and_then(serde_json::Value::as_str)
            .map(str::trim)
            .filter(|s| !s.is_empty())
            .map(str::to_string)
    }

    #[derive(Debug, PartialEq, Eq)]
    enum CallbackEvent {
        Ignore,
        Code(String),
        Error(String),
    }

    fn parse_callback_request(request: &str, expected_state: &str) -> CallbackEvent {
        let Some(first_line) = request.lines().next() else {
            return CallbackEvent::Ignore;
        };
        let mut parts = first_line.split_whitespace();
        let Some(method) = parts.next() else {
            return CallbackEvent::Ignore;
        };
        let Some(target) = parts.next() else {
            return CallbackEvent::Ignore;
        };
        if method != "GET" {
            return CallbackEvent::Ignore;
        }
        if target.starts_with("/favicon") {
            return CallbackEvent::Ignore;
        }
        let Ok(parsed) = url::Url::parse(&format!("http://localhost{target}")) else {
            return CallbackEvent::Error("AUTH: Yêu cầu phản hồi OAuth không hợp lệ.".into());
        };
        let mut code = None;
        let mut state = None;
        let mut err = None;
        for (k, v) in parsed.query_pairs() {
            match k.as_ref() {
                "code" => code = Some(v.into_owned()),
                "state" => state = Some(v.into_owned()),
                "error" => err = Some(v.into_owned()),
                _ => {}
            }
        }
        if let Some(error) = err {
            return CallbackEvent::Error(format!("AUTH: Đăng nhập Google bị hủy hoặc từ chối ({error})."));
        }
        if state.as_deref() != Some(expected_state) {
            return CallbackEvent::Error("AUTH: Mã xác nhận state OAuth không khớp.".into());
        }
        match code.filter(|c| !c.is_empty()) {
            Some(c) => CallbackEvent::Code(c),
            None => CallbackEvent::Error("AUTH: Google không trả về mã xác thực.".into()),
        }
    }

    fn html_response(ok: bool, title: &str, message: &str) -> String {
        let color = if ok { "#107c41" } else { "#a1281d" };
        let body = format!(
            "<!doctype html><html lang=\"vi\"><head><meta charset=\"utf-8\"><title>{title}</title>\
             <style>body{{font-family:'Segoe UI',system-ui,sans-serif;display:grid;place-items:center;min-height:100vh;margin:0;background:#f3f4f6;color:#213444}}\
             .card{{background:#fff;border:1px solid #d8dee6;border-radius:10px;padding:28px 34px;max-width:440px;text-align:center;box-shadow:0 8px 24px #1c283e1f}}\
             h1{{font-size:18px;margin:0 0 10px;color:{color}}}p{{margin:0;font-size:13.5px;line-height:1.5;color:#52667a}}</style></head>\
             <body><div class=\"card\"><h1>{title}</h1><p>{message}</p></div></body></html>"
        );
        format!(
            "HTTP/1.1 200 OK\r\nContent-Type: text/html; charset=utf-8\r\nContent-Length: {}\r\nConnection: close\r\n\r\n{}",
            body.len(),
            body
        )
    }

    /// Reads up to the end of the request line, which carries the whole callback.
    fn read_request_line(stream: &mut TcpStream) -> String {
        // Windows and macOS hand out sockets that inherit the listener's non-blocking mode,
        // so a request that is still on its way would read as empty and lose the code.
        let _ = stream.set_nonblocking(false);
        let _ = stream.set_read_timeout(Some(Duration::from_secs(2)));
        let mut request = Vec::new();
        let mut buf = [0u8; 4096];
        while request.len() < 16 * 1024 && !request.contains(&b'\n') {
            match stream.read(&mut buf) {
                Ok(n) if n > 0 => request.extend_from_slice(&buf[..n]),
                _ => break,
            }
        }
        String::from_utf8_lossy(&request).into_owned()
    }

    fn wait_for_oauth_code(
        listener: TcpListener,
        expected_state: String,
        cancelled: &AtomicBool,
    ) -> Result<String, String> {
        listener
            .set_nonblocking(true)
            .map_err(|e| format!("AUTH: Không cấu hình được cổng nhận phản hồi OAuth: {e}"))?;
        let started = Instant::now();
        loop {
            if cancelled.load(Ordering::SeqCst) {
                return Err(OAUTH_CANCELLED.into());
            }
            if started.elapsed() >= OAUTH_CALLBACK_TIMEOUT {
                return Err("AUTH: Hết thời gian chờ đăng nhập Google. Vui lòng thử lại.".into());
            }
            match listener.accept() {
                Ok((mut stream, _)) => {
                    let request = read_request_line(&mut stream);
                    match parse_callback_request(&request, &expected_state) {
                        CallbackEvent::Ignore => {
                            let _ = stream.write_all(b"HTTP/1.1 204 No Content\r\nConnection: close\r\n\r\n");
                            let _ = stream.flush();
                            continue;
                        }
                        CallbackEvent::Code(code) => {
                            let resp = html_response(
                                true,
                                "Đăng nhập Google thành công",
                                "Bạn có thể đóng thẻ trình duyệt này và quay lại ứng dụng.",
                            );
                            let _ = stream.write_all(resp.as_bytes());
                            let _ = stream.flush();
                            return Ok(code);
                        }
                        CallbackEvent::Error(msg) => {
                            let resp = html_response(
                                false,
                                "Đăng nhập không thành công",
                                "Vui lòng đóng thẻ này và thử lại trong ứng dụng.",
                            );
                            let _ = stream.write_all(resp.as_bytes());
                            let _ = stream.flush();
                            return Err(msg);
                        }
                    }
                }
                Err(e) if e.kind() == std::io::ErrorKind::WouldBlock => {
                    std::thread::sleep(Duration::from_millis(50));
                }
                Err(e) => {
                    return Err(format!("AUTH: Lỗi khi nhận phản hồi OAuth: {e}"));
                }
            }
        }
    }

    fn open_in_browser(url: &str) -> Result<(), String> {
        #[cfg(target_os = "windows")]
        let status = Command::new("rundll32")
            .args(["url.dll,FileProtocolHandler", url])
            .spawn();
        #[cfg(target_os = "macos")]
        let status = Command::new("open").arg(url).spawn();
        #[cfg(all(not(target_os = "windows"), not(target_os = "macos")))]
        let status = Command::new("xdg-open").arg(url).spawn();

        status
            .map(|_| ())
            .map_err(|e| format!("AUTH: Không mở được trình duyệt để đăng nhập Google: {e}"))
    }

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
        oauth_token_path: PathBuf,
        env_dir: PathBuf,
        oauth_cancelled: Arc<AtomicBool>,
        token: Mutex<Option<CachedToken>>,
        drive_scope_fallback: AtomicBool,
        http: reqwest::Client,
    }

    impl GoogleAuthManager {
        #[cfg(test)]
        pub fn new(credentials_path: PathBuf) -> Self {
            let parent = credentials_path
                .parent()
                .map(Path::to_path_buf)
                .unwrap_or_else(|| PathBuf::from("."));
            let oauth_token_path = parent.join("google-oauth-token.json");
            Self::with_paths(credentials_path, oauth_token_path, parent)
        }

        pub fn with_paths(
            credentials_path: PathBuf,
            oauth_token_path: PathBuf,
            env_dir: PathBuf,
        ) -> Self {
            Self {
                credentials_path,
                oauth_token_path,
                env_dir,
                oauth_cancelled: Arc::new(AtomicBool::new(false)),
                token: Mutex::new(None),
                drive_scope_fallback: AtomicBool::new(false),
                http: reqwest::Client::builder()
                    .timeout(Duration::from_secs(20))
                    .build()
                    .expect("Không khởi tạo được HTTP client"),
            }
        }

        fn oauth_client(&self) -> Option<OAuthClientConfig> {
            OAuthClientConfig::load(&self.env_dir)
        }

        fn oauth_session(&self) -> Option<OAuthSession> {
            let raw = fs::read_to_string(&self.oauth_token_path).ok()?;
            let session: OAuthSession = serde_json::from_str(&raw).ok()?;
            if session.refresh_token.trim().is_empty() {
                return None;
            }
            Some(session)
        }

        fn save_oauth_session(&self, session: &OAuthSession) -> Result<(), String> {
            let raw = serde_json::to_vec_pretty(session)
                .map_err(|_| "AUTH: Không mã hóa được phiên đăng nhập Google.".to_string())?;
            write_file_atomic(&self.oauth_token_path, &raw)
        }

        fn clear_oauth_session(&self) {
            match fs::remove_file(&self.oauth_token_path) {
                Ok(()) => {}
                Err(e) if e.kind() == std::io::ErrorKind::NotFound => {}
                Err(_) => {}
            }
        }

        /// False once the user signed out or switched accounts while a refresh was in flight.
        fn is_current_session(&self, refresh_token: &str) -> bool {
            self.oauth_session()
                .is_some_and(|s| s.refresh_token == refresh_token)
        }

        fn clear_cached_token(&self) {
            if let Ok(mut guard) = self.token.lock() {
                *guard = None;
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
            let oauth_configured = self.oauth_client().is_some();
            if oauth_configured {
                if let Some(session) = self.oauth_session() {
                    return Ok(AuthStatus {
                        configured: true,
                        signed_in: true,
                        email: session.email,
                        mode: Some("oauth".into()),
                        oauth_configured: true,
                    });
                }
            }
            let credentials = match self.credentials() {
                // A damaged service-account file must not hide the Google sign-in option.
                Err(_) if oauth_configured => None,
                other => other?,
            };
            if let Some(c) = credentials {
                return Ok(AuthStatus {
                    configured: true,
                    signed_in: true,
                    email: Some(c.client_email),
                    mode: Some("service_account".into()),
                    oauth_configured,
                });
            }
            Ok(AuthStatus {
                configured: oauth_configured,
                signed_in: false,
                email: None,
                mode: None,
                oauth_configured,
            })
        }

        pub fn save_config(&self, raw: &str) -> Result<AuthStatus, String> {
            let raw = raw.trim_start_matches('\u{feff}').trim();
            let credentials = Credentials::parse(raw)?;
            write_file_atomic(&self.credentials_path, raw.as_bytes())?;
            self.drive_scope_fallback
                .store(false, std::sync::atomic::Ordering::Relaxed);
            self.clear_cached_token();
            let oauth_configured = self.oauth_client().is_some();
            if oauth_configured && self.oauth_session().is_some() {
                return self.status();
            }
            Ok(AuthStatus {
                configured: true,
                signed_in: true,
                email: Some(credentials.client_email),
                mode: Some("service_account".into()),
                oauth_configured,
            })
        }

        pub async fn sign_in_oauth(&self) -> Result<AuthStatus, String> {
            let config = self.oauth_client().ok_or_else(|| {
                "AUTH: Thiếu biến môi trường GOOGLE_OAUTH_CLIENT_ID / GOOGLE_OAUTH_CLIENT_SECRET trong tệp .env."
                    .to_string()
            })?;
            self.oauth_cancelled.store(false, Ordering::SeqCst);
            let listener = TcpListener::bind(("127.0.0.1", 0))
                .map_err(|e| format!("AUTH: Không mở được cổng nội bộ cho OAuth: {e}"))?;
            let port = listener
                .local_addr()
                .map_err(|e| format!("AUTH: Không xác định được cổng OAuth: {e}"))?
                .port();
            let redirect_uri = build_redirect_uri(&config.redirect_uri, port);
            let state = random_token(32)?;
            let code_verifier = random_token(32)?;
            let code_challenge =
                URL_SAFE_NO_PAD.encode(Sha256::digest(code_verifier.as_bytes()));
            let auth_url = build_auth_url(&config, &redirect_uri, &state, &code_challenge)?;
            open_in_browser(&auth_url)?;

            let cancelled = Arc::clone(&self.oauth_cancelled);
            let code = tauri::async_runtime::spawn_blocking(move || {
                wait_for_oauth_code(listener, state, &cancelled)
            })
            .await
            .map_err(|e| format!("AUTH: Luồng chờ OAuth bị gián đoạn: {e}"))??;

            let body = url::form_urlencoded::Serializer::new(String::new())
                .append_pair("grant_type", "authorization_code")
                .append_pair("code", &code)
                .append_pair("client_id", &config.client_id)
                .append_pair("client_secret", &config.client_secret)
                .append_pair("redirect_uri", &redirect_uri)
                .append_pair("code_verifier", &code_verifier)
                .finish();
            let response = self
                .http
                .post(&config.token_uri)
                .header("Content-Type", "application/x-www-form-urlencoded")
                .body(body)
                .send()
                .await
                .map_err(|e| format!("NETWORK: Không kết nối được máy chủ token Google: {e}"))?;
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
                return Err(format!("AUTH: Google từ chối cấp token OAuth ({error})."));
            }
            let access_token = json
                .get("access_token")
                .and_then(serde_json::Value::as_str)
                .filter(|s| !s.is_empty())
                .ok_or("AUTH: Google không trả về access_token.")?
                .to_string();
            let refresh_token = json
                .get("refresh_token")
                .and_then(serde_json::Value::as_str)
                .filter(|s| !s.is_empty())
                .ok_or("AUTH: Google không trả về refresh_token. Hãy thử đăng nhập lại.")?
                .to_string();
            let expires_in = json
                .get("expires_in")
                .and_then(serde_json::Value::as_u64)
                .unwrap_or(3600);
            let mut email = json
                .get("id_token")
                .and_then(serde_json::Value::as_str)
                .and_then(extract_email_from_id_token);
            if email.is_none() {
                if let Ok(resp) = self
                    .http
                    .get(USERINFO_URL)
                    .bearer_auth(&access_token)
                    .send()
                    .await
                {
                    if let Ok(info) = resp.json::<serde_json::Value>().await {
                        email = info
                            .get("email")
                            .and_then(serde_json::Value::as_str)
                            .map(str::trim)
                            .filter(|s| !s.is_empty())
                            .map(str::to_string);
                    }
                }
            }
            let session = OAuthSession {
                refresh_token,
                email,
                access_token: Some(access_token),
                expires_at: now_unix().saturating_add(expires_in),
            };
            if self.oauth_cancelled.load(Ordering::SeqCst) {
                return Err(OAUTH_CANCELLED.into());
            }
            self.save_oauth_session(&session)?;
            self.clear_cached_token();
            self.status()
        }

        /// Stops a sign-in that is still waiting for the browser.
        pub fn cancel_oauth(&self) {
            self.oauth_cancelled.store(true, Ordering::SeqCst);
        }

        pub fn sign_out_oauth(&self) -> Result<AuthStatus, String> {
            self.clear_oauth_session();
            self.clear_cached_token();
            self.status()
        }

        async fn valid_oauth_token(
            &self,
            config: &OAuthClientConfig,
            mut session: OAuthSession,
            force_refresh: bool,
        ) -> Result<String, String> {
            if !force_refresh {
                if let Some(ref token) = session.access_token {
                    if !token.is_empty() && now_unix().saturating_add(60) < session.expires_at {
                        return Ok(token.clone());
                    }
                }
            }
            let body = url::form_urlencoded::Serializer::new(String::new())
                .append_pair("grant_type", "refresh_token")
                .append_pair("client_id", &config.client_id)
                .append_pair("client_secret", &config.client_secret)
                .append_pair("refresh_token", &session.refresh_token)
                .finish();
            let response = self
                .http
                .post(&config.token_uri)
                .header("Content-Type", "application/x-www-form-urlencoded")
                .body(body)
                .send()
                .await
                .map_err(|e| format!("NETWORK: Không kết nối được máy chủ xác thực Google: {e}"))?;
            let success = response.status().is_success();
            let json: serde_json::Value = response
                .json()
                .await
                .map_err(|_| "AUTH: Phản hồi làm mới token Google không hợp lệ.")?;
            if !success {
                let error = json
                    .get("error")
                    .and_then(serde_json::Value::as_str)
                    .unwrap_or("unknown_error");
                if error == "invalid_grant" {
                    if self.is_current_session(&session.refresh_token) {
                        self.clear_oauth_session();
                    }
                    return Err(
                        "AUTH: Phiên đăng nhập Google đã hết hạn. Vui lòng đăng nhập lại.".into(),
                    );
                }
                return Err(format!("AUTH: Google từ chối làm mới token ({error})."));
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
            let current = self.is_current_session(&session.refresh_token);
            if let Some(rotated) = json
                .get("refresh_token")
                .and_then(serde_json::Value::as_str)
                .filter(|s| !s.is_empty())
            {
                session.refresh_token = rotated.to_string();
            }
            session.access_token = Some(access_token.clone());
            session.expires_at = now_unix().saturating_add(expires_in);
            if current {
                let _ = self.save_oauth_session(&session);
            }
            Ok(access_token)
        }

        pub async fn valid_access_token(&self, force_refresh: bool) -> Result<String, String> {
            if let (Some(config), Some(session)) = (self.oauth_client(), self.oauth_session()) {
                return self.valid_oauth_token(&config, session, force_refresh).await;
            }
            // Re-read credentials on every request so replacing the key takes effect without a restart.
            let credentials = self.credentials()?.ok_or_else(|| {
                "AUTH: Chưa đăng nhập Google hoặc cấu hình tài khoản dịch vụ Google Sheets."
                    .to_string()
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
                    .map_err(|e| {
                        format!("NETWORK: Không kết nối được máy chủ xác thực Google: {e}")
                    })?;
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

        #[test]
        fn parses_dotenv_and_builds_oauth_url() {
            let map = parse_dotenv(
                "\u{feff}# comment\n\nGOOGLE_OAUTH_CLIENT_ID=\"cid-123\"\nGOOGLE_OAUTH_CLIENT_SECRET='sec-456'\n",
            );
            assert_eq!(map.get("GOOGLE_OAUTH_CLIENT_ID").map(String::as_str), Some("cid-123"));
            assert_eq!(map.get("GOOGLE_OAUTH_CLIENT_SECRET").map(String::as_str), Some("sec-456"));

            let cfg = OAuthClientConfig {
                client_id: "cid-123".into(),
                client_secret: "sec-456".into(),
                auth_uri: DEFAULT_AUTH_URL.into(),
                token_uri: TOKEN_URL.into(),
                redirect_uri: DEFAULT_REDIRECT_URI.into(),
            };
            let redirect = build_redirect_uri(&cfg.redirect_uri, 49152);
            assert_eq!(redirect, "http://localhost:49152");
            let url = build_auth_url(&cfg, &redirect, "st", "ch").unwrap();
            assert!(url.contains("client_id=cid-123"));
            assert!(url.contains("redirect_uri=http%3A%2F%2Flocalhost%3A49152"));
            assert!(url.contains("code_challenge=ch"));
            assert!(url.contains("code_challenge_method=S256"));
            assert!(url.contains("state=st"));
        }

        #[test]
        fn parses_callback_and_id_token_email() {
            assert_eq!(
                parse_callback_request("GET /favicon.ico HTTP/1.1\r\n", "abc"),
                CallbackEvent::Ignore
            );
            assert_eq!(
                parse_callback_request("GET /?code=xyz&state=abc HTTP/1.1\r\n", "abc"),
                CallbackEvent::Code("xyz".into())
            );
            assert!(matches!(
                parse_callback_request("GET /?code=xyz&state=wrong HTTP/1.1\r\n", "abc"),
                CallbackEvent::Error(_)
            ));
            assert!(matches!(
                parse_callback_request("GET /?error=access_denied&state=abc HTTP/1.1\r\n", "abc"),
                CallbackEvent::Error(_)
            ));
            let payload = URL_SAFE_NO_PAD.encode(br#"{"email":"user@example.com"}"#);
            assert_eq!(
                extract_email_from_id_token(&format!("h.{payload}.s")).as_deref(),
                Some("user@example.com")
            );
        }

        #[test]
        fn callback_waits_for_a_late_request_and_can_be_cancelled() {
            let listener = TcpListener::bind(("127.0.0.1", 0)).unwrap();
            let address = listener.local_addr().unwrap();
            let cancelled = Arc::new(AtomicBool::new(false));
            let flag = Arc::clone(&cancelled);
            let waiting =
                std::thread::spawn(move || wait_for_oauth_code(listener, "abc".into(), &flag));
            // The browser connects first and sends its request in pieces a moment later.
            let mut client = TcpStream::connect(address).unwrap();
            for part in ["GET /?code=x", "yz&state=abc HTTP/1.1\r\n\r\n"] {
                std::thread::sleep(Duration::from_millis(200));
                if client.write_all(part.as_bytes()).is_err() {
                    break;
                }
            }
            std::thread::sleep(Duration::from_millis(200));
            cancelled.store(true, Ordering::SeqCst); // Never hang the test if the code was lost.
            assert_eq!(waiting.join().unwrap().as_deref(), Ok("xyz"));

            let idle = TcpListener::bind(("127.0.0.1", 0)).unwrap();
            assert_eq!(
                wait_for_oauth_code(idle, "abc".into(), &cancelled),
                Err(OAUTH_CANCELLED.to_string())
            );
        }

        #[test]
        fn refresh_finishing_after_sign_out_does_not_restore_the_session() {
            let dir = tempfile::tempdir().unwrap();
            let token_path = dir.path().join("google-oauth-token.json");
            let manager = GoogleAuthManager::with_paths(
                dir.path().join("google-sheet.json"),
                token_path.clone(),
                dir.path().to_path_buf(),
            );
            let session = OAuthSession {
                refresh_token: "rt-old".into(),
                email: None,
                access_token: None,
                expires_at: 0,
            };
            manager.save_oauth_session(&session).unwrap();
            let server = TcpListener::bind(("127.0.0.1", 0)).unwrap();
            let config = OAuthClientConfig {
                client_id: "cid".into(),
                client_secret: "sec".into(),
                auth_uri: DEFAULT_AUTH_URL.into(),
                token_uri: format!("http://{}/token", server.local_addr().unwrap()),
                redirect_uri: DEFAULT_REDIRECT_URI.into(),
            };
            let signed_out = token_path.clone();
            let google = std::thread::spawn(move || {
                let (mut stream, _) = server.accept().unwrap();
                let _ = stream.read(&mut [0u8; 4096]);
                fs::remove_file(signed_out).unwrap();
                let body = r#"{"access_token":"at-new","expires_in":3600}"#;
                write!(
                    stream,
                    "HTTP/1.1 200 OK\r\nContent-Type: application/json\r\nContent-Length: {}\r\nConnection: close\r\n\r\n{body}",
                    body.len()
                )
                .unwrap();
            });
            let token = tauri::async_runtime::block_on(
                manager.valid_oauth_token(&config, session, false),
            );
            google.join().unwrap();
            assert_eq!(token.as_deref(), Ok("at-new"));
            assert!(!token_path.exists());
        }

        #[test]
        fn oauth_status_precedence_and_sign_out() {
            let dir = tempfile::tempdir().unwrap();
            let env_dir = dir.path();
            fs::write(
                env_dir.join(".env"),
                "GOOGLE_OAUTH_CLIENT_ID=cid\nGOOGLE_OAUTH_CLIENT_SECRET=sec\n",
            )
            .unwrap();
            let creds = env_dir.join("google-sheet.json");
            let token_path = env_dir.join("google-oauth-token.json");
            let manager = GoogleAuthManager::with_paths(creds, token_path.clone(), env_dir.to_path_buf());
            let initial = manager.status().unwrap();
            assert!(initial.oauth_configured);
            assert!(initial.configured);
            assert!(!initial.signed_in);
            assert_eq!(initial.mode, None);

            manager
                .save_oauth_session(&OAuthSession {
                    refresh_token: "rt-1".into(),
                    email: Some("me@example.com".into()),
                    access_token: Some("at-1".into()),
                    expires_at: now_unix() + 3600,
                })
                .unwrap();
            let signed_in = manager.status().unwrap();
            assert!(signed_in.signed_in);
            assert_eq!(signed_in.mode.as_deref(), Some("oauth"));
            assert_eq!(signed_in.email.as_deref(), Some("me@example.com"));

            let signed_out = manager.sign_out_oauth().unwrap();
            assert!(!signed_out.signed_in);
            assert_eq!(signed_out.mode, None);
            assert!(signed_out.oauth_configured);
            assert!(!token_path.exists());

            fs::write(env_dir.join("google-sheet.json"), "{ hỏng").unwrap();
            let damaged = manager.status().unwrap();
            assert!(damaged.oauth_configured && !damaged.signed_in);
        }
    }
}

#[cfg(feature = "desktop")]
pub use service_account::GoogleAuthManager;
