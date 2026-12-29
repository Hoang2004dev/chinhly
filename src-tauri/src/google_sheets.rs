//! Google Sheets REST API v4 integration using Service Account RS256 JWT authentication.
//! Private keys and OAuth tokens remain strictly inside native Rust memory.
#![cfg_attr(not(feature = "desktop"), allow(dead_code))]

use crate::recent_files::{RecentGoogleSheet, RecentStore};
use base64::{engine::general_purpose::URL_SAFE_NO_PAD, Engine as _};
use rsa::{
    pkcs1v15::SigningKey,
    pkcs8::DecodePrivateKey,
    signature::{SignatureEncoding, Signer},
    RsaPrivateKey,
};
use serde::{Deserialize, Serialize};
use serde_json::{json, Value};
use sha2::Sha256;
use std::{
    collections::HashMap,
    env,
    fs,
    io::Read,
    path::{Path, PathBuf},
    sync::{Mutex, OnceLock},
    time::{Duration, SystemTime, UNIX_EPOCH},
};
use uuid::Uuid;

type Res<T> = Result<T, String>;

const SHEETS_SCOPE: &str = "https://www.googleapis.com/auth/spreadsheets https://www.googleapis.com/auth/drive";
const DEFAULT_TOKEN_URI: &str = "https://oauth2.googleapis.com/token";
const SHEETS_API_BASE: &str = "https://sheets.googleapis.com/v4/spreadsheets";
const DRIVE_API_BASE: &str = "https://www.googleapis.com/drive/v3/files";
const MAX_KEY_BYTES: u64 = 512 * 1024;

#[derive(Clone, Deserialize)]
struct ServiceAccountKey {
    #[serde(rename = "type")]
    kind: String,
    #[serde(default)]
    project_id: String,
    client_email: String,
    private_key: String,
    #[serde(default)]
    token_uri: String,
}

#[derive(Clone)]
struct CachedToken {
    key_path: PathBuf,
    client_email: String,
    access_token: String,
    expires_at: u64,
}

#[derive(Default)]
pub struct GoogleAuthState {
    cached: Mutex<Option<CachedToken>>,
}

pub struct GoogleSession {
    pub spreadsheet_id: String,
    pub title: String,
    pub sheets: Mutex<HashMap<i64, SheetTracker>>,
}

#[derive(Clone)]
pub struct SheetTracker {
    pub title: String,
    pub row_count: u32,
    pub col_count: u32,
}

#[derive(Default)]
pub struct GoogleRegistry(pub Mutex<HashMap<String, std::sync::Arc<GoogleSession>>>);

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ServiceAccountStatus {
    pub configured: bool,
    pub client_email: String,
    pub project_id: String,
    pub file_name: String,
    pub source: String,
    pub warning: String,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct GoogleSheetMeta {
    pub id: String,
    pub gid: i64,
    pub name: String,
    pub color: String,
    pub visible: bool,
    pub row_count: u32,
    pub col_count: u32,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct GoogleWorkbookInfo {
    pub session_id: String,
    pub spreadsheet_id: String,
    pub title: String,
    pub url: String,
    pub active_gid: Option<i64>,
    pub sheets: Vec<GoogleSheetMeta>,
}

#[derive(Clone, Debug, Default, Serialize, Deserialize)]
#[serde(default, rename_all = "camelCase")]
pub struct GoogleCellStyle {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub font: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub size: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub bold: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub italic: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub underline: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub color: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub fill: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub align: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub valign: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub wrap: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub borders: Option<Value>,
}

#[derive(Clone, Debug, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct GoogleCellView {
    pub text: String,
    pub raw: String,
    pub formula: bool,
    pub style: GoogleCellStyle,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub note: Option<String>,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq, Serialize, Deserialize)]
pub struct GoogleMergeRange {
    pub r1: u32,
    pub c1: u32,
    pub r2: u32,
    pub c2: u32,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct GoogleSheetGrid {
    pub id: String,
    pub gid: i64,
    pub name: String,
    pub color: String,
    pub max_row: u32,
    pub max_col: u32,
    pub grid_rows: u32,
    pub grid_cols: u32,
    pub cells: HashMap<String, GoogleCellView>,
    pub widths: HashMap<u32, u32>,
    pub heights: HashMap<u32, u32>,
    pub merges: Vec<GoogleMergeRange>,
    pub protected: bool,
}

#[derive(Clone, Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct GoogleCellPatch {
    pub r: u32,
    pub c: u32,
    #[serde(default)]
    pub has_value: bool,
    #[serde(default)]
    pub value: String,
    #[serde(default)]
    pub formula: bool,
    #[serde(default)]
    pub format: Option<GoogleCellStyle>,
    #[serde(default)]
    pub has_note: bool,
    #[serde(default)]
    pub note: String,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct GoogleCommentReply {
    pub id: String,
    pub author: String,
    pub text: String,
    pub time: String,
    pub action: String,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct GoogleCommentItem {
    pub id: String,
    pub author: String,
    pub text: String,
    pub time: String,
    pub resolved: bool,
    pub sheet: String,
    pub cell: String,
    pub quoted: String,
    pub replies: Vec<GoogleCommentReply>,
}

#[derive(Clone, Debug, Deserialize)]
#[serde(tag = "op", rename_all = "camelCase")]
pub enum GoogleSyncOp {
    #[serde(rename_all = "camelCase")]
    DuplicateSheet {
        temp_id: String,
        source_sheet_id: String,
        insert_index: u32,
        new_name: String,
    },
    #[serde(rename_all = "camelCase")]
    DeleteSheet {
        sheet_id: String,
    },
    #[serde(rename_all = "camelCase")]
    UpdateSheetProps {
        sheet_id: String,
        name: Option<String>,
        index: Option<u32>,
        color: Option<String>,
    },
    #[serde(rename_all = "camelCase")]
    InsertDimension {
        sheet_id: String,
        dimension: String,
        start_index: u32,
        count: u32,
        inherit_from_before: bool,
    },
    #[serde(rename_all = "camelCase")]
    DeleteDimension {
        sheet_id: String,
        dimension: String,
        start_index: u32,
        count: u32,
    },
    #[serde(rename_all = "camelCase")]
    UpdateDimensionSize {
        sheet_id: String,
        dimension: String,
        index: u32,
        pixel_size: u32,
    },
    #[serde(rename_all = "camelCase")]
    MoveDimension {
        sheet_id: String,
        dimension: String,
        start_index: u32,
        end_index: u32,
        destination_index: u32,
    },
    #[serde(rename_all = "camelCase")]
    MergeCells {
        sheet_id: String,
        r1: u32,
        c1: u32,
        r2: u32,
        c2: u32,
    },
    #[serde(rename_all = "camelCase")]
    UnmergeCells {
        sheet_id: String,
        r1: u32,
        c1: u32,
        r2: u32,
        c2: u32,
    },
    #[serde(rename_all = "camelCase")]
    UpdateCells {
        sheet_id: String,
        cells: Vec<GoogleCellPatch>,
    },
    #[serde(rename_all = "camelCase")]
    FormatCatalog {
        sheet_id: String,
        last_row: u32,
        #[serde(default)]
        merge_rows: Vec<u32>,
        #[serde(default)]
        black_text: bool,
        #[serde(default)]
        white_background: bool,
        #[serde(default)]
        clear_notes: bool,
        #[serde(default)]
        extra_cols: Option<String>,
    },
}

#[derive(Clone, Debug, Default, Deserialize)]
#[serde(default, rename_all = "camelCase")]
pub struct GoogleCatalogFormatOptions {
    pub black_text: bool,
    pub white_background: bool,
    pub clear_notes: bool,
    pub extra_cols: Option<String>,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct GoogleTabColorBatchResult {
    pub updated_ids: Vec<String>,
    pub unchanged_ids: Vec<String>,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct GoogleTargetTabInfo {
    pub gid: i64,
    pub name: String,
    pub hidden: bool,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct GoogleTargetTabsResult {
    pub spreadsheet_id: String,
    pub title: String,
    pub tabs: Vec<GoogleTargetTabInfo>,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct GoogleSaveResult {
    pub spreadsheet_id: String,
    pub title: String,
    pub new_gids: HashMap<String, i64>,
    pub applied_requests: usize,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct GoogleCatalogFormattedSheet {
    pub id: String,
    pub last_row: u32,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct GoogleCatalogBatchResult {
    pub formatted_count: usize,
    pub formatted_sheets: Vec<GoogleCatalogFormattedSheet>,
    pub warnings: Vec<String>,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct GoogleRenumberSttChange {
    pub r: u32,
    pub c: u32,
    pub value: String,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct GoogleRenumberSttSheetResult {
    pub id: String,
    pub changes: Vec<GoogleRenumberSttChange>,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct GoogleRenumberSttResult {
    pub updated_sheet_count: usize,
    pub updated_cell_count: usize,
    pub updated_sheets: Vec<GoogleRenumberSttSheetResult>,
    pub warnings: Vec<String>,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct GoogleColumnsVisibilityResult {
    pub updated_sheet_count: usize,
    pub updated_column_count: usize,
    pub updated_sheets: Vec<String>,
    pub warnings: Vec<String>,
}

#[derive(Clone, Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct PushSheetPayload {
    pub name: String,
    #[serde(default)]
    pub color: String,
    pub max_row: u32,
    pub max_col: u32,
    #[serde(default)]
    pub cells: HashMap<String, GoogleCellView>,
    #[serde(default)]
    pub widths: HashMap<u32, u32>,
    #[serde(default)]
    pub heights: HashMap<u32, u32>,
    #[serde(default)]
    pub merges: Vec<GoogleMergeRange>,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct GooglePushResult {
    pub spreadsheet_id: String,
    pub spreadsheet_title: String,
    pub url: String,
    pub first_gid: Option<i64>,
    pub pushed_tabs: Vec<String>,
}

pub fn parse_spreadsheet_input(input: &str) -> Res<(String, Option<i64>)> {
    let trimmed = input.trim();
    if trimmed.is_empty() {
        return Err("Hãy nhập liên kết hoặc ID bảng tính Google Sheets.".into());
    }
    if trimmed.contains("docs.google.com/spreadsheets") || trimmed.starts_with("http://") || trimmed.starts_with("https://") {
        let Some(pos) = trimmed.find("/spreadsheets/") else {
            return Err("Liên kết không phải bảng tính Google Sheets (https://docs.google.com/spreadsheets/d/...).".into());
        };
        let tail = &trimmed[pos + "/spreadsheets/".len()..];
        let after_d = if let Some(rest) = tail.strip_prefix("d/") {
            rest
        } else if let Some(u_rest) = tail.strip_prefix("u/") {
            let Some(slash) = u_rest.find("/d/") else {
                return Err("Không tìm thấy mã bảng tính (/d/...) trong liên kết.".into());
            };
            &u_rest[slash + 3..]
        } else {
            return Err("Không tìm thấy mã bảng tính (/d/...) trong liên kết.".into());
        };
        let id_end = after_d
            .find(|c: char| ['/', '?', '#', '&'].contains(&c))
            .unwrap_or(after_d.len());
        let id = &after_d[..id_end];
        if !is_valid_spreadsheet_id(id) {
            return Err("Mã bảng tính trong liên kết không hợp lệ.".into());
        }
        let gid = extract_gid(&after_d[id_end..]);
        return Ok((id.to_string(), gid));
    }

    let (raw_id, suffix) = match trimmed.find(['#', '?']) {
        Some(idx) => (&trimmed[..idx], &trimmed[idx..]),
        None => (trimmed, ""),
    };
    if is_valid_spreadsheet_id(raw_id) {
        let gid = extract_gid(suffix);
        return Ok((raw_id.to_string(), gid));
    }
    Err("Hãy dán liên kết https://docs.google.com/spreadsheets/d/... hoặc mã ID bảng tính hợp lệ.".into())
}

fn is_valid_spreadsheet_id(id: &str) -> bool {
    id.len() >= 15
        && id.len() <= 128
        && id
            .chars()
            .all(|c| c.is_ascii_alphanumeric() || c == '-' || c == '_')
}

fn extract_gid(tail: &str) -> Option<i64> {
    for part in tail.split(['?', '#', '&']) {
        if let Some(val) = part.strip_prefix("gid=") {
            if !val.is_empty() && val.chars().all(|c| c.is_ascii_digit()) {
                if let Ok(parsed) = val.parse::<i64>() {
                    return Some(parsed);
                }
            }
        }
    }
    None
}

pub fn build_spreadsheet_url(spreadsheet_id: &str, gid: Option<i64>) -> String {
    match gid {
        Some(g) => format!("https://docs.google.com/spreadsheets/d/{spreadsheet_id}/edit#gid={g}"),
        None => format!("https://docs.google.com/spreadsheets/d/{spreadsheet_id}/edit"),
    }
}

pub fn quote_a1_sheet(title: &str) -> String {
    format!("'{}'", title.replace('\'', "''"))
}

pub fn encode_uri_component(s: &str) -> String {
    let mut out = String::with_capacity(s.len() * 2);
    for b in s.as_bytes() {
        match *b {
            b'A'..=b'Z' | b'a'..=b'z' | b'0'..=b'9' | b'-' | b'_' | b'.' | b'~' => {
                out.push(*b as char);
            }
            _ => {
                out.push('%');
                out.push_str(&format!("{b:02X}"));
            }
        }
    }
    out
}

pub fn decode_uri_component(s: &str) -> String {
    let bytes = s.as_bytes();
    let mut out = Vec::with_capacity(bytes.len());
    let mut i = 0;
    while i < bytes.len() {
        if bytes[i] == b'%' && i + 2 < bytes.len() {
            if let Ok(hex_str) = std::str::from_utf8(&bytes[i + 1..i + 3]) {
                if let Ok(val) = u8::from_str_radix(hex_str, 16) {
                    out.push(val);
                    i += 3;
                    continue;
                }
            }
        }
        out.push(bytes[i]);
        i += 1;
    }
    String::from_utf8_lossy(&out).into_owned()
}

pub fn col_letters(mut col: u32) -> String {
    let mut chars = Vec::new();
    while col > 0 {
        let rem = ((col - 1) % 26) as u8;
        chars.push((b'A' + rem) as char);
        col = (col - 1) / 26;
    }
    chars.into_iter().rev().collect()
}

pub fn cell_addr(row: u32, col: u32) -> String {
    format!("{}{}", col_letters(col), row)
}

pub fn parse_cell_addr(addr: &str) -> Option<(u32, u32)> {
    let mut col: u32 = 0;
    let mut split_idx = 0;
    for (i, ch) in addr.char_indices() {
        if ch.is_ascii_alphabetic() {
            col = col.checked_mul(26)?.checked_add((ch.to_ascii_uppercase() as u8 - b'A' + 1) as u32)?;
            split_idx = i + ch.len_utf8();
        } else {
            break;
        }
    }
    if col == 0 || col > 512 || split_idx == 0 || split_idx >= addr.len() {
        return None;
    }
    let row: u32 = addr[split_idx..].parse().ok()?;
    if row == 0 || row > 100_000 {
        return None;
    }
    Some((row, col))
}

fn load_and_validate_key(path: &Path) -> Res<(ServiceAccountKey, RsaPrivateKey)> {
    let meta = fs::metadata(path)
        .map_err(|e| format!("Không đọc được tệp Service Account {}: {e}", file_label(path)))?;
    if !meta.is_file() {
        return Err("Đường dẫn Service Account không phải là tệp thông thường.".into());
    }
    if meta.len() > MAX_KEY_BYTES {
        return Err("Tệp JSON vượt quá kích thước cho phép (512 KB).".into());
    }
    let mut text = String::new();
    fs::File::open(path)
        .and_then(|f| f.take(MAX_KEY_BYTES + 1).read_to_string(&mut text))
        .map_err(|e| format!("Không mở được tệp JSON: {e}"))?;
    let parsed: ServiceAccountKey = serde_json::from_str(&text)
        .map_err(|_| "Tệp JSON không đúng định dạng Google Service Account.".to_string())?;
    if parsed.kind != "service_account" {
        return Err("Tệp JSON này không phải loại \"service_account\" của Google Cloud.".into());
    }
    if parsed.client_email.trim().is_empty() || !parsed.client_email.contains('@') {
        return Err("Tệp Service Account thiếu client_email hợp lệ.".into());
    }
    let rsa_key = RsaPrivateKey::from_pkcs8_pem(parsed.private_key.trim())
        .map_err(|_| "Khóa private_key trong tệp Service Account không hợp lệ (cần PKCS#8 PEM).".to_string())?;
    Ok((parsed, rsa_key))
}

fn file_label(path: &Path) -> String {
    path.file_name()
        .unwrap_or_default()
        .to_string_lossy()
        .into_owned()
}

fn scan_dir_for_service_account(dir: &Path) -> Option<PathBuf> {
    let entries = fs::read_dir(dir).ok()?;
    let mut candidates: Vec<PathBuf> = entries
        .filter_map(|e| e.ok().map(|item| item.path()))
        .filter(|p| {
            p.extension()
                .and_then(|ext| ext.to_str())
                .is_some_and(|ext| ext.eq_ignore_ascii_case("json"))
                && p.file_name()
                    .and_then(|n| n.to_str())
                    .is_some_and(|n| {
                        let lower = n.to_ascii_lowercase();
                        !matches!(
                            lower.as_str(),
                            "package.json"
                                | "package-lock.json"
                                | "tsconfig.json"
                                | "opencode.json"
                                | "plugin.json"
                                | "mcp_config.json"
                                | "tauri.conf.json"
                                | "online-installer.json"
                                | "recent-documents.json"
                        )
                    })
        })
        .collect();
    candidates.sort();
    candidates.into_iter().find(|p| load_and_validate_key(p).is_ok())
}

fn discover_service_account_path(recent: &RecentStore) -> (Option<(PathBuf, &'static str)>, String) {
    let mut warning = String::new();
    if let Ok(saved) = recent.read() {
        if let Some(path) = saved.service_account {
            if path.exists() {
                match load_and_validate_key(&path) {
                    Ok(_) => return (Some((path, "saved")), warning),
                    Err(e) => warning = e,
                }
            } else {
                warning = format!(
                    "Tệp Service Account đã lưu ({}) không còn tồn tại.",
                    file_label(&path)
                );
            }
        }
    }

    if let Some(env_path) = env::var_os("GOOGLE_APPLICATION_CREDENTIALS").map(PathBuf::from) {
        if env_path.exists() && load_and_validate_key(&env_path).is_ok() {
            return (Some((env_path, "env")), warning);
        }
    }

    let mut search_dirs = Vec::new();
    if let Ok(cwd) = env::current_dir() {
        let mut cur: Option<&Path> = Some(&cwd);
        for _ in 0..4 {
            if let Some(d) = cur {
                search_dirs.push(d.join("DAY_HO_SO_LEN_SHEETS"));
                search_dirs.push(d.to_path_buf());
                cur = d.parent();
            }
        }
    }
    if let Ok(exe) = env::current_exe() {
        let mut cur = exe.parent();
        for _ in 0..4 {
            if let Some(d) = cur {
                search_dirs.push(d.join("DAY_HO_SO_LEN_SHEETS"));
                cur = d.parent();
            }
        }
    }
    #[cfg(target_os = "windows")]
    for drive in ["E:\\", "D:\\", "C:\\", "F:\\"] {
        search_dirs.push(PathBuf::from(drive).join("cds").join("DAY_HO_SO_LEN_SHEETS"));
        search_dirs.push(PathBuf::from(drive).join("DAY_HO_SO_LEN_SHEETS"));
    }

    for dir in search_dirs {
        if dir.is_dir() {
            if let Some(found) = scan_dir_for_service_account(&dir) {
                return (Some((found, "auto")), warning);
            }
        }
    }
    (None, warning)
}

pub fn auth_status(recent: &RecentStore) -> ServiceAccountStatus {
    let (found, warning) = discover_service_account_path(recent);
    if let Some((path, source)) = found {
        if let Ok((key, _)) = load_and_validate_key(&path) {
            return ServiceAccountStatus {
                configured: true,
                client_email: key.client_email,
                project_id: key.project_id,
                file_name: file_label(&path),
                source: source.to_string(),
                warning,
            };
        }
    }
    ServiceAccountStatus {
        configured: false,
        client_email: String::new(),
        project_id: String::new(),
        file_name: String::new(),
        source: String::new(),
        warning,
    }
}

pub fn set_service_account_file(
    path: &Path,
    recent: &RecentStore,
    auth: &GoogleAuthState,
) -> Res<ServiceAccountStatus> {
    let canonical = path
        .canonicalize()
        .map_err(|e| format!("Mở tệp Service Account: {e}"))?;
    let (key, _) = load_and_validate_key(&canonical)?;
    recent
        .remember_service_account(&canonical)
        .map_err(|e| format!("Không lưu được cấu hình Service Account: {e}"))?;
    if let Ok(mut guard) = auth.cached.lock() {
        *guard = None;
    }
    Ok(ServiceAccountStatus {
        configured: true,
        client_email: key.client_email,
        project_id: key.project_id,
        file_name: file_label(&canonical),
        source: "saved".into(),
        warning: String::new(),
    })
}

fn now_epoch_secs() -> Res<u64> {
    SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .map(|d| d.as_secs())
        .map_err(|_| "Đồng hồ hệ thống không hợp lệ.".to_string())
}

fn sign_service_account_jwt(key: &ServiceAccountKey, rsa_key: RsaPrivateKey, now: u64) -> Res<String> {
    let token_uri = if key.token_uri.trim().is_empty() {
        DEFAULT_TOKEN_URI
    } else {
        key.token_uri.trim()
    };
    let header = URL_SAFE_NO_PAD.encode(r#"{"alg":"RS256","typ":"JWT"}"#.as_bytes());
    let claims_json = serde_json::to_vec(&json!({
        "iss": key.client_email.trim(),
        "scope": SHEETS_SCOPE,
        "aud": token_uri,
        "iat": now,
        "exp": now + 3600,
    }))
    .map_err(|e| e.to_string())?;
    let claims = URL_SAFE_NO_PAD.encode(&claims_json);
    let signing_input = format!("{header}.{claims}");
    let signing_key = SigningKey::<Sha256>::new(rsa_key);
    let sig = signing_key.sign(signing_input.as_bytes());
    let encoded_sig = URL_SAFE_NO_PAD.encode(sig.to_bytes());
    Ok(format!("{signing_input}.{encoded_sig}"))
}

fn http_agent() -> Res<ureq::Agent> {
    static AGENT: OnceLock<ureq::Agent> = OnceLock::new();
    if let Some(agent) = AGENT.get() {
        return Ok(agent.clone());
    }
    let tls = native_tls::TlsConnector::new()
        .map_err(|e| format!("Không khởi tạo được kết nối bảo mật TLS: {e}"))?;
    let agent = ureq::AgentBuilder::new()
        .tls_connector(std::sync::Arc::new(tls))
        .timeout_connect(Duration::from_secs(15))
        .timeout_read(Duration::from_secs(60))
        .timeout_write(Duration::from_secs(60))
        .build();
    let _ = AGENT.set(agent.clone());
    Ok(AGENT.get().cloned().unwrap_or(agent))
}

fn obtain_access_token(recent: &RecentStore, auth: &GoogleAuthState) -> Res<(String, String)> {
    let (found, _) = discover_service_account_path(recent);
    let Some((path, _)) = found else {
        return Err("Chưa có tệp Service Account JSON. Hãy bấm “Chọn file JSON…” trong hộp thoại Google Sheets.".into());
    };
    let now = now_epoch_secs()?;
    if let Ok(guard) = auth.cached.lock() {
        if let Some(ref cached) = *guard {
            if cached.key_path == path && now + 90 < cached.expires_at {
                return Ok((cached.access_token.clone(), cached.client_email.clone()));
            }
        }
    }

    let (key, rsa_key) = load_and_validate_key(&path)?;
    let jwt = sign_service_account_jwt(&key, rsa_key, now)?;
    let token_uri = if key.token_uri.trim().is_empty() {
        DEFAULT_TOKEN_URI
    } else {
        key.token_uri.trim()
    };
    let body = format!(
        "grant_type={}&assertion={}",
        encode_uri_component("urn:ietf:params:oauth:grant-type:jwt-bearer"),
        encode_uri_component(&jwt)
    );
    let resp = http_agent()?
        .post(token_uri)
        .set("Content-Type", "application/x-www-form-urlencoded")
        .send_string(&body);
    let json_val: Value = match resp {
        Ok(ok) => ok.into_json().map_err(|e| format!("Phản hồi OAuth không hợp lệ: {e}"))?,
        Err(ureq::Error::Status(code, err_resp)) => {
            let detail = err_resp.into_string().unwrap_or_default();
            return Err(format!("Xác thực Service Account thất bại (HTTP {code}): {detail}"));
        }
        Err(ureq::Error::Transport(t)) => {
            return Err(format!("Không kết nối được máy chủ Google OAuth: {t}"));
        }
    };
    let token = json_val
        .get("access_token")
        .and_then(Value::as_str)
        .ok_or("Phản hồi Google OAuth thiếu access_token.")?
        .to_string();
    let expires_in = json_val
        .get("expires_in")
        .and_then(Value::as_u64)
        .unwrap_or(3600);
    let email = key.client_email.clone();
    if let Ok(mut guard) = auth.cached.lock() {
        *guard = Some(CachedToken {
            key_path: path,
            client_email: email.clone(),
            access_token: token.clone(),
            expires_at: now + expires_in,
        });
    }
    Ok((token, email))
}

fn format_google_api_error(code: u16, raw_body: &str, client_email: &str) -> String {
    let parsed_msg = serde_json::from_str::<Value>(raw_body)
        .ok()
        .and_then(|v| {
            v.get("error")
                .and_then(|e| e.get("message"))
                .and_then(Value::as_str)
                .map(str::to_owned)
        })
        .unwrap_or_else(|| raw_body.chars().take(280).collect());
    match code {
        403 => format!(
            "Google Sheets từ chối quyền truy cập (403). Hãy bấm Chia sẻ trên bảng tính và cấp quyền cho {client_email} (Người xem để đọc, hoặc Người chỉnh sửa để lưu). Chi tiết: {parsed_msg}"
        ),
        404 => format!(
            "Không tìm thấy bảng tính Google Sheets (404). Kiểm tra lại liên kết/ID hoặc chia sẻ cho {client_email}."
        ),
        429 => "Google Sheets vượt giới hạn tần suất gọi API (429). Hãy chờ vài giây rồi thử lại.".into(),
        _ => format!("Lỗi Google Sheets API (HTTP {code}): {parsed_msg}"),
    }
}

const DEFAULT_RETRY_DELAYS_MS: &[u64] = &[2000, 5000, 10000, 20000];

fn is_retryable_http_status(code: u16) -> bool {
    matches!(code, 429 | 500 | 502 | 503)
}

fn retry_delay_from_response(resp: &ureq::Response, fallback_ms: u64) -> Duration {
    if let Some(raw) = resp.header("Retry-After") {
        if let Ok(secs) = raw.trim().parse::<u64>() {
            return Duration::from_secs(secs.min(65));
        }
    }
    Duration::from_millis(fallback_ms)
}

fn send_google_json_with_delays<F>(
    client_email: &str,
    transport_prefix: &str,
    invalid_json_prefix: &str,
    retry_delays_ms: &[u64],
    mut make_call: F,
) -> Res<Value>
where
    F: FnMut() -> Result<ureq::Response, ureq::Error>,
{
    let max_attempts = retry_delays_ms.len() + 1;
    for attempt in 0..max_attempts {
        match make_call() {
            Ok(resp) => {
                return resp
                    .into_json()
                    .map_err(|e| format!("{invalid_json_prefix}: {e}"));
            }
            Err(ureq::Error::Status(code, resp)) => {
                if is_retryable_http_status(code) && attempt < retry_delays_ms.len() {
                    let delay = retry_delay_from_response(&resp, retry_delays_ms[attempt]);
                    drop(resp);
                    if !delay.is_zero() {
                        std::thread::sleep(delay);
                    }
                    continue;
                }
                let text = resp.into_string().unwrap_or_default();
                return Err(format_google_api_error(code, &text, client_email));
            }
            Err(ureq::Error::Transport(t)) => {
                if attempt < retry_delays_ms.len() {
                    let delay = Duration::from_millis(retry_delays_ms[attempt].min(2000));
                    if !delay.is_zero() {
                        std::thread::sleep(delay);
                    }
                    continue;
                }
                return Err(format!("{transport_prefix}: {t}"));
            }
        }
    }
    unreachable!()
}

fn api_get_with_delays(
    url: &str,
    token: &str,
    client_email: &str,
    retry_delays_ms: &[u64],
) -> Res<Value> {
    let agent = http_agent()?;
    let auth = format!("Bearer {token}");
    send_google_json_with_delays(
        client_email,
        "Mất kết nối tới Google Sheets",
        "Dữ liệu JSON từ Google Sheets không hợp lệ",
        retry_delays_ms,
        || agent.get(url).set("Authorization", &auth).call(),
    )
}

fn api_post_with_delays(
    url: &str,
    token: &str,
    client_email: &str,
    payload: &Value,
    retry_delays_ms: &[u64],
) -> Res<Value> {
    let agent = http_agent()?;
    let auth = format!("Bearer {token}");
    send_google_json_with_delays(
        client_email,
        "Mất kết nối khi lưu lên Google Sheets",
        "Dữ liệu phản hồi từ Google Sheets không hợp lệ",
        retry_delays_ms,
        || agent.post(url).set("Authorization", &auth).send_json(payload.clone()),
    )
}

fn api_get(url: &str, token: &str, client_email: &str) -> Res<Value> {
    api_get_with_delays(url, token, client_email, DEFAULT_RETRY_DELAYS_MS)
}

fn api_post(url: &str, token: &str, client_email: &str, payload: &Value) -> Res<Value> {
    api_post_with_delays(url, token, client_email, payload, DEFAULT_RETRY_DELAYS_MS)
}

fn api_delete(url: &str, token: &str, client_email: &str) -> Res<()> {
    match http_agent()?
        .delete(url)
        .set("Authorization", &format!("Bearer {token}"))
        .call()
    {
        Ok(_) => Ok(()),
        Err(ureq::Error::Status(code, resp)) => {
            let text = resp.into_string().unwrap_or_default();
            Err(format_google_api_error(code, &text, client_email))
        }
        Err(ureq::Error::Transport(t)) => {
            Err(format!("Mất kết nối khi xóa trên Google Drive: {t}"))
        }
    }
}

fn format_drive_comment_error(err: String) -> String {
    if err.contains("Google Drive API has not been used")
        || err.contains("drive.googleapis.com")
        || err.contains("accessNotConfigured")
    {
        return "Chưa bật Google Drive API cho dự án Service Account. Vào Google Cloud Console → APIs & Services → Enable Google Drive API để dùng Nhận xét trực tuyến (Ghi chú ô vẫn hoạt động bình thường).".into();
    }
    err
}

fn rgb_to_hex(rgb: &Value) -> Option<String> {
    // Google Sheets API uses Proto3 JSON, which omits zero-valued fields.
    // Therefore pure black (#000000) is serialized as an empty object `{}`.
    let obj = rgb.as_object()?;
    let comp = |k: &str| -> u8 {
        let v = obj.get(k).and_then(Value::as_f64).unwrap_or(0.0);
        (v.clamp(0.0, 1.0) * 255.0).round() as u8
    };
    Some(format!("#{:02x}{:02x}{:02x}", comp("red"), comp("green"), comp("blue")))
}

fn default_theme_hex(theme_name: &str) -> Option<&'static str> {
    match theme_name {
        "TEXT" => Some("#000000"),
        "BACKGROUND" => Some("#ffffff"),
        "ACCENT1" => Some("#4285f4"),
        "ACCENT2" => Some("#ea4335"),
        "ACCENT3" => Some("#fbbc04"),
        "ACCENT4" => Some("#34a853"),
        "ACCENT5" => Some("#ff6d01"),
        "ACCENT6" => Some("#46bdc6"),
        "LINK" => Some("#1155cc"),
        _ => None,
    }
}

fn parse_theme_colors(root: &Value) -> HashMap<String, String> {
    let mut map = HashMap::new();
    let Some(arr) = root
        .get("properties")
        .and_then(|p| p.get("spreadsheetTheme"))
        .and_then(|t| t.get("themeColors"))
        .and_then(Value::as_array)
    else {
        return map;
    };
    for item in arr {
        let Some(kind) = item.get("colorType").and_then(Value::as_str) else {
            continue;
        };
        if let Some(hex) = item
            .get("color")
            .and_then(|c| c.get("rgbColor"))
            .and_then(rgb_to_hex)
        {
            map.insert(kind.to_string(), hex);
        }
    }
    map
}

fn extract_color_style(style: &Value, theme_colors: &HashMap<String, String>) -> Option<String> {
    if let Some(rgb) = style.get("rgbColor") {
        if let Some(hex) = rgb_to_hex(rgb) {
            return Some(hex);
        }
    }
    if let Some(theme_name) = style.get("themeColor").and_then(Value::as_str) {
        if let Some(hex) = theme_colors.get(theme_name) {
            return Some(hex.clone());
        }
        if let Some(fallback) = default_theme_hex(theme_name) {
            return Some(fallback.to_string());
        }
    }
    None
}

pub fn hex_to_rgb_json(hex: &str) -> Option<Value> {
    let s = hex.trim().strip_prefix('#')?;
    if s.len() != 6 {
        return None;
    }
    let r = u8::from_str_radix(&s[0..2], 16).ok()?;
    let g = u8::from_str_radix(&s[2..4], 16).ok()?;
    let b = u8::from_str_radix(&s[4..6], 16).ok()?;
    Some(json!({
        "red": (r as f64) / 255.0,
        "green": (g as f64) / 255.0,
        "blue": (b as f64) / 255.0,
    }))
}

fn extract_tab_color(props: &Value, theme_colors: &HashMap<String, String>) -> String {
    props
        .get("tabColorStyle")
        .and_then(|s| extract_color_style(s, theme_colors))
        .or_else(|| props.get("tabColor").and_then(rgb_to_hex))
        .unwrap_or_default()
}

struct ParsedMeta {
    spreadsheet_id: String,
    title: String,
    sheets: Vec<GoogleSheetMeta>,
}

fn fetch_spreadsheet_meta(
    spreadsheet_id: &str,
    token: &str,
    client_email: &str,
) -> Res<ParsedMeta> {
    fetch_spreadsheet_meta_with_base(spreadsheet_id, token, client_email, SHEETS_API_BASE)
}

fn fetch_spreadsheet_meta_with_base(
    spreadsheet_id: &str,
    token: &str,
    client_email: &str,
    sheets_api_base: &str,
) -> Res<ParsedMeta> {
    let fields = encode_uri_component(
        "spreadsheetId,properties(title,spreadsheetTheme.themeColors),sheets(properties(sheetId,title,index,hidden,sheetType,tabColorStyle,tabColor,gridProperties(rowCount,columnCount)))",
    );
    let url = format!("{sheets_api_base}/{spreadsheet_id}?includeGridData=false&fields={fields}");
    let data = api_get(&url, token, client_email)?;
    let theme_colors = parse_theme_colors(&data);
    let title = data
        .get("properties")
        .and_then(|p| p.get("title"))
        .and_then(Value::as_str)
        .unwrap_or("Google Sheets")
        .to_string();
    let mut sheets = Vec::new();
    if let Some(arr) = data.get("sheets").and_then(Value::as_array) {
        for item in arr {
            let Some(props) = item.get("properties") else { continue };
            let sheet_type = props
                .get("sheetType")
                .and_then(Value::as_str)
                .unwrap_or("GRID");
            if sheet_type != "GRID" {
                continue;
            }
            let gid = props.get("sheetId").and_then(Value::as_i64).unwrap_or(0);
            let name = props
                .get("title")
                .and_then(Value::as_str)
                .unwrap_or("Sheet")
                .to_string();
            let hidden = props.get("hidden").and_then(Value::as_bool).unwrap_or(false);
            let grid = props.get("gridProperties");
            let row_count = grid
                .and_then(|g| g.get("rowCount"))
                .and_then(Value::as_u64)
                .unwrap_or(1000) as u32;
            let col_count = grid
                .and_then(|g| g.get("columnCount"))
                .and_then(Value::as_u64)
                .unwrap_or(26) as u32;
            sheets.push(GoogleSheetMeta {
                id: format!("gid:{gid}"),
                gid,
                name,
                color: extract_tab_color(props, &theme_colors),
                visible: !hidden,
                row_count: row_count.max(1),
                col_count: col_count.max(1),
            });
        }
    }
    if !sheets.iter().any(|s| s.visible) {
        return Err("Bảng tính Google Sheets không có tab hiển thị nào.".into());
    }
    Ok(ParsedMeta {
        spreadsheet_id: spreadsheet_id.to_string(),
        title,
        sheets,
    })
}

pub fn open_spreadsheet(
    url_or_id: &str,
    explicit_gid: Option<i64>,
    remember_active: bool,
    recent: &RecentStore,
    auth: &GoogleAuthState,
    registry: &GoogleRegistry,
) -> Res<GoogleWorkbookInfo> {
    open_spreadsheet_with_base(
        url_or_id,
        explicit_gid,
        remember_active,
        recent,
        auth,
        registry,
        SHEETS_API_BASE,
    )
}

fn open_spreadsheet_with_base(
    url_or_id: &str,
    explicit_gid: Option<i64>,
    remember_active: bool,
    recent: &RecentStore,
    auth: &GoogleAuthState,
    registry: &GoogleRegistry,
    sheets_api_base: &str,
) -> Res<GoogleWorkbookInfo> {
    let (spreadsheet_id, parsed_gid) = parse_spreadsheet_input(url_or_id)?;
    let requested_gid = explicit_gid.or(parsed_gid);
    let (token, email) = obtain_access_token(recent, auth)?;
    let meta = fetch_spreadsheet_meta_with_base(&spreadsheet_id, &token, &email, sheets_api_base)?;

    let active_gid = requested_gid
        .filter(|g| meta.sheets.iter().any(|s| s.visible && s.gid == *g))
        .or_else(|| meta.sheets.iter().find(|s| s.visible).map(|s| s.gid));

    let mut trackers = HashMap::with_capacity(meta.sheets.len());
    for s in &meta.sheets {
        trackers.insert(
            s.gid,
            SheetTracker {
                title: s.name.clone(),
                row_count: s.row_count,
                col_count: s.col_count,
            },
        );
    }

    let session_id = Uuid::new_v4().to_string();
    let session = std::sync::Arc::new(GoogleSession {
        spreadsheet_id: meta.spreadsheet_id.clone(),
        title: meta.title.clone(),
        sheets: Mutex::new(trackers),
    });
    registry
        .0
        .lock()
        .map_err(|_| "Phiên Google Sheets bị gián đoạn.".to_string())?
        .insert(session_id.clone(), session);

    let url = build_spreadsheet_url(&meta.spreadsheet_id, active_gid);
    let _ = recent.remember_google_sheet(
        RecentGoogleSheet {
            spreadsheet_id: meta.spreadsheet_id.clone(),
            title: meta.title.clone(),
            url: url.clone(),
            gid: active_gid,
        },
        remember_active,
    );

    Ok(GoogleWorkbookInfo {
        session_id,
        spreadsheet_id: meta.spreadsheet_id,
        title: meta.title,
        url,
        active_gid,
        sheets: meta.sheets,
    })
}

pub fn reopen_session(
    session_id: &str,
    active_gid: Option<i64>,
    recent: &RecentStore,
    auth: &GoogleAuthState,
    registry: &GoogleRegistry,
) -> Res<GoogleWorkbookInfo> {
    let spreadsheet_id = {
        let map = registry
            .0
            .lock()
            .map_err(|_| "Phiên Google Sheets bị gián đoạn.".to_string())?;
        let sess = map
            .get(session_id)
            .ok_or("Phiên Google Sheets đã đóng. Hãy mở lại bảng tính.")?;
        sess.spreadsheet_id.clone()
    };
    open_spreadsheet(&spreadsheet_id, active_gid, true, recent, auth, registry)
}

pub fn remember_active_session(
    session_id: &str,
    active_gid: Option<i64>,
    recent: &RecentStore,
    registry: &GoogleRegistry,
) -> Res<()> {
    let session = {
        let guard = registry.0.lock().map_err(|_| "Phiên Google Sheets bị gián đoạn.".to_string())?;
        guard.get(session_id).cloned().ok_or("Phiên Google Sheets đã đóng hoặc không hợp lệ.")?
    };
    if let Some(gid) = active_gid {
        if !session.sheets.lock().map_err(|_| "Phiên sheet bị gián đoạn.".to_string())?.contains_key(&gid) {
            return Err("Không tìm thấy tab trong phiên Google Sheets.".into());
        }
    }
    recent.remember_google_sheet(RecentGoogleSheet {
        spreadsheet_id: session.spreadsheet_id.clone(),
        title: session.title.clone(),
        url: build_spreadsheet_url(&session.spreadsheet_id, active_gid),
        gid: active_gid,
    }, true).map_err(|e| format!("Không lưu được bảng tính gần đây: {e}"))
}

pub fn refresh_session_meta(
    session_id: &str,
    recent: &RecentStore,
    auth: &GoogleAuthState,
    registry: &GoogleRegistry,
) -> Res<Vec<GoogleSheetMeta>> {
    let session = {
        let guard = registry
            .0
            .lock()
            .map_err(|_| "Phiên Google Sheets bị gián đoạn.".to_string())?;
        guard
            .get(session_id)
            .cloned()
            .ok_or("Phiên Google Sheets đã đóng hoặc không hợp lệ.")?
    };
    let (token, email) = obtain_access_token(recent, auth)?;
    let refreshed = fetch_spreadsheet_meta(&session.spreadsheet_id, &token, &email)?;
    let mut guard = session
        .sheets
        .lock()
        .map_err(|_| "Phiên sheet bị gián đoạn.".to_string())?;
    guard.clear();
    for s in &refreshed.sheets {
        guard.insert(
            s.gid,
            SheetTracker {
                title: s.name.clone(),
                row_count: s.row_count,
                col_count: s.col_count,
            },
        );
    }
    Ok(refreshed.sheets)
}

pub fn close_session(session_id: &str, registry: &GoogleRegistry) {
    if let Ok(mut guard) = registry.0.lock() {
        guard.remove(session_id);
    }
}

/// Export only a tab belonging to the active session; no document changes.
pub fn export_sheet_pdf(session_id: &str, gid: i64, recent: &RecentStore, auth: &GoogleAuthState, registry: &GoogleRegistry) -> Res<Vec<u8>> {
    export_sheet_pdf_with_base(
        session_id,
        gid,
        recent,
        auth,
        registry,
        "https://docs.google.com/spreadsheets/d",
    )
}

fn export_sheet_pdf_with_base(
    session_id: &str,
    gid: i64,
    recent: &RecentStore,
    auth: &GoogleAuthState,
    registry: &GoogleRegistry,
    docs_base_url: &str,
) -> Res<Vec<u8>> {
    let session = {
        let guard=registry.0.lock().map_err(|_| "Phiên Google Sheets bị gián đoạn.".to_string())?;
        guard.get(session_id).cloned().ok_or("Phiên Google Sheets đã đóng.")?
    };
    if gid < 0 || !session.sheets.lock().map_err(|_| "Phiên sheet bị gián đoạn.".to_string())?.contains_key(&gid) {
        return Err("Không tìm thấy tab cần xuất PDF trong phiên hiện tại.".into());
    }
    let (token,email)=obtain_access_token(recent,auth)?;
    let url=format!("{docs_base_url}/{}/export?format=pdf&exportFormat=pdf&size=A4&portrait=true&scale=2&fitw=true&top_margin=0.3937&bottom_margin=0.1969&left_margin=0.3937&right_margin=0.3937&gridlines=false&sheetnames=false&printtitle=false&pagenum=UNDEFINED&printdate=false&printtime=false&fzr=false&fzc=false&attachment=false&gid={gid}",session.spreadsheet_id);
    let response=http_agent()?.get(&url).set("Authorization",&format!("Bearer {token}")).call();
    let response=match response {
        Ok(response)=>response,
        Err(ureq::Error::Status(code,response))=>return Err(format_google_api_error(code,&response.into_string().unwrap_or_default(),&email)),
        Err(ureq::Error::Transport(error))=>return Err(format!("Không tải được PDF từ Google Sheets: {error}")),
    };
    const MAX_PRINT_BYTES:u64=128*1024*1024;
    let mut bytes=Vec::new();
    response.into_reader().take(MAX_PRINT_BYTES+1).read_to_end(&mut bytes).map_err(|e| format!("Không đọc được PDF từ Google Sheets: {e}"))?;
    if bytes.len() as u64>MAX_PRINT_BYTES || !bytes.starts_with(b"%PDF") {return Err("Google không trả về PDF hợp lệ hoặc PDF vượt giới hạn 128 MiB.".into());}
    Ok(bytes)
}

fn parse_cell_from_google(val: &Value) -> Option<GoogleCellView> {
    let formatted = val
        .get("formattedValue")
        .and_then(Value::as_str)
        .unwrap_or("");
    let uev = val.get("userEnteredValue");
    let eff_fmt = val.get("effectiveFormat").or_else(|| val.get("userEnteredFormat"));

    let mut formula = false;
    let mut text = formatted.to_string();
    let mut raw = formatted.to_string();
    let mut has_user_val = false;

    if let Some(u) = uev {
        if let Some(f) = u.get("formulaValue").and_then(Value::as_str) {
            has_user_val = true;
            formula = true;
            raw = f.to_string();
            if text.is_empty() {
                text = f.to_string();
            }
        } else if let Some(s) = u.get("stringValue").and_then(Value::as_str) {
            has_user_val = !s.is_empty();
            if text.is_empty() {
                text = s.to_string();
            }
            raw = if s.starts_with('=') || s.starts_with('\'') {
                format!("'{s}")
            } else {
                s.to_string()
            };
        } else if let Some(n) = u.get("numberValue").and_then(Value::as_f64) {
            has_user_val = true;
            let plain = if n.fract() == 0.0 && n.abs() < (i64::MAX as f64) {
                format!("{}", n as i64)
            } else {
                n.to_string()
            };
            if text.is_empty() {
                text = plain.clone();
            }
            // Keep date-like formatted text (e.g. 12/05/2023) as raw so editing does not expose serial numbers.
            raw = if text.contains('/') || text.contains('-') && !plain.starts_with('-') {
                text.clone()
            } else {
                plain
            };
        } else if let Some(b) = u.get("boolValue").and_then(Value::as_bool) {
            has_user_val = true;
            text = if b { "TRUE".into() } else { "FALSE".into() };
            raw = text.clone();
        }
    }

    let mut style = GoogleCellStyle::default();
    let mut has_notable_fill = false;
    let mut has_border = false;
    if let Some(fmt) = eff_fmt {
        if let Some(borders) = fmt.get("borders").and_then(Value::as_object) {
            has_border = borders.values().any(|b| b.get("style").and_then(Value::as_str).is_some_and(|s| s != "NONE"));
            if has_border { style.borders = Some(Value::Object(borders.clone())); }
        }
        if let Some(bg) = fmt.get("backgroundColor").and_then(rgb_to_hex) {
            if !bg.eq_ignore_ascii_case("#ffffff") {
                style.fill = Some(bg);
                has_notable_fill = true;
            }
        }
        if let Some(tf) = fmt.get("textFormat") {
            if let Some(ff) = tf.get("fontFamily").and_then(Value::as_str) {
                if !ff.is_empty() {
                    style.font = Some(ff.to_string());
                }
            }
            if let Some(fsz) = tf.get("fontSize").and_then(Value::as_f64) {
                if fsz > 0.0 {
                    style.size = Some(fsz);
                }
            }
            if tf.get("bold").and_then(Value::as_bool) == Some(true) {
                style.bold = Some(true);
            }
            if tf.get("italic").and_then(Value::as_bool) == Some(true) {
                style.italic = Some(true);
            }
            if tf.get("underline").and_then(Value::as_bool) == Some(true) {
                style.underline = Some(true);
            }
            if let Some(fg) = tf.get("foregroundColor").and_then(rgb_to_hex) {
                if !fg.eq_ignore_ascii_case("#000000") {
                    style.color = Some(fg);
                }
            }
        }
        if let Some(ha) = fmt.get("horizontalAlignment").and_then(Value::as_str) {
            style.align = match ha {
                "CENTER" => Some("center".into()),
                "RIGHT" => Some("right".into()),
                "LEFT" => Some("left".into()),
                _ => None,
            };
        }
        if let Some(va) = fmt.get("verticalAlignment").and_then(Value::as_str) {
            style.valign = match va {
                "TOP" => Some("top".into()),
                "BOTTOM" => Some("bottom".into()),
                "MIDDLE" => Some("center".into()),
                _ => None,
            };
        }
        if let Some(ws) = fmt.get("wrapStrategy").and_then(Value::as_str) {
            if ws == "WRAP" {
                style.wrap = Some(true);
            }
        }
    }

    let note = val
        .get("note")
        .and_then(Value::as_str)
        .filter(|s| !s.is_empty())
        .map(str::to_owned);

    if !has_user_val && text.is_empty() && !has_notable_fill && !has_border && note.is_none() {
        return None;
    }

    Some(GoogleCellView {
        text,
        raw,
        formula,
        style,
        note,
    })
}

pub fn read_sheet_grid(
    session_id: &str,
    gid: i64,
    recent: &RecentStore,
    auth: &GoogleAuthState,
    registry: &GoogleRegistry,
) -> Res<GoogleSheetGrid> {
    read_sheet_grid_with_base(session_id, gid, recent, auth, registry, SHEETS_API_BASE)
}

fn read_sheet_grid_with_base(
    session_id: &str,
    gid: i64,
    recent: &RecentStore,
    auth: &GoogleAuthState,
    registry: &GoogleRegistry,
    sheets_api_base: &str,
) -> Res<GoogleSheetGrid> {
    let session = {
        let guard = registry
            .0
            .lock()
            .map_err(|_| "Phiên Google Sheets bị gián đoạn.".to_string())?;
        guard
            .get(session_id)
            .cloned()
            .ok_or("Phiên Google Sheets đã đóng hoặc không hợp lệ.")?
    };

    let (token, email) = obtain_access_token(recent, auth)?;

    let sheet_title = {
        let guard = session
            .sheets
            .lock()
            .map_err(|_| "Phiên sheet bị gián đoạn.".to_string())?;
        guard.get(&gid).map(|t| t.title.clone())
    };
    let title = match sheet_title {
        Some(t) => t,
        None => {
            let refreshed =
                fetch_spreadsheet_meta_with_base(&session.spreadsheet_id, &token, &email, sheets_api_base)?;
            let mut guard = session
                .sheets
                .lock()
                .map_err(|_| "Phiên sheet bị gián đoạn.".to_string())?;
            for s in &refreshed.sheets {
                guard.insert(
                    s.gid,
                    SheetTracker {
                        title: s.name.clone(),
                        row_count: s.row_count,
                        col_count: s.col_count,
                    },
                );
            }
            refreshed
                .sheets
                .into_iter()
                .find(|s| s.gid == gid)
                .map(|s| s.name)
                .ok_or_else(|| format!("Không tìm thấy tab gid={gid} trên Google Sheets."))?
        }
    };

    let range_param = encode_uri_component(&quote_a1_sheet(&title));
    let fields = encode_uri_component(
        "properties(spreadsheetTheme.themeColors),sheets(properties(sheetId,title,tabColorStyle,tabColor,gridProperties(rowCount,columnCount)),merges,data(startRow,startColumn,rowData(values(formattedValue,userEnteredValue,note,effectiveFormat(backgroundColor,textFormat,horizontalAlignment,verticalAlignment,wrapStrategy,borders))),rowMetadata(pixelSize,hiddenByUser),columnMetadata(pixelSize,hiddenByUser)))",
    );
    let url = format!(
        "{sheets_api_base}/{}?ranges={range_param}&includeGridData=true&fields={fields}",
        session.spreadsheet_id
    );
    let resp = api_get(&url, &token, &email)?;
    let theme_colors = parse_theme_colors(&resp);
    let sheet_val = resp
        .get("sheets")
        .and_then(Value::as_array)
        .and_then(|arr| {
            arr.iter().find(|s| {
                s.get("properties")
                    .and_then(|p| p.get("sheetId"))
                    .and_then(Value::as_i64)
                    == Some(gid)
            })
        })
        .or_else(|| resp.get("sheets").and_then(Value::as_array).and_then(|a| a.first()))
        .ok_or("Phản hồi Google Sheets không có dữ liệu tab yêu cầu.")?;

    let props = sheet_val.get("properties").unwrap_or(&Value::Null);
    let actual_name = props
        .get("title")
        .and_then(Value::as_str)
        .unwrap_or(&title)
        .to_string();
    let color = extract_tab_color(props, &theme_colors);
    let grid_rows = props
        .get("gridProperties")
        .and_then(|g| g.get("rowCount"))
        .and_then(Value::as_u64)
        .unwrap_or(1000) as u32;
    let grid_cols = props
        .get("gridProperties")
        .and_then(|g| g.get("columnCount"))
        .and_then(Value::as_u64)
        .unwrap_or(26) as u32;

    let mut max_row: u32 = 1;
    let mut max_col: u32 = 1;
    let mut cells = HashMap::new();
    let mut widths = HashMap::new();
    let mut heights = HashMap::new();
    let mut merges = Vec::new();

    if let Some(merge_arr) = sheet_val.get("merges").and_then(Value::as_array) {
        for m in merge_arr {
            let sr = m.get("startRowIndex").and_then(Value::as_u64).unwrap_or(0) as u32;
            let er = m.get("endRowIndex").and_then(Value::as_u64).unwrap_or(0) as u32;
            let sc = m.get("startColumnIndex").and_then(Value::as_u64).unwrap_or(0) as u32;
            let ec = m.get("endColumnIndex").and_then(Value::as_u64).unwrap_or(0) as u32;
            if er > sr && ec > sc && er <= 100_000 && ec <= 512 {
                merges.push(GoogleMergeRange {
                    r1: sr + 1,
                    c1: sc + 1,
                    r2: er,
                    c2: ec,
                });
                max_row = max_row.max(er);
                max_col = max_col.max(ec);
            }
        }
    }

    if let Some(data_blocks) = sheet_val.get("data").and_then(Value::as_array) {
        for block in data_blocks {
            let start_row = block.get("startRow").and_then(Value::as_u64).unwrap_or(0) as u32;
            let start_col = block.get("startColumn").and_then(Value::as_u64).unwrap_or(0) as u32;

            if let Some(col_meta) = block.get("columnMetadata").and_then(Value::as_array) {
                for (idx, cm) in col_meta.iter().enumerate() {
                    let c = start_col + (idx as u32) + 1;
                    if c > 512 {
                        break;
                    }
                    let hidden = cm.get("hiddenByUser").and_then(Value::as_bool).unwrap_or(false);
                    if hidden {
                        widths.insert(c, 0);
                    } else if let Some(px) = cm.get("pixelSize").and_then(Value::as_u64) {
                        widths.insert(c, (px as u32).clamp(1, 1785));
                    }
                }
            }

            if let Some(row_meta) = block.get("rowMetadata").and_then(Value::as_array) {
                for (idx, rm) in row_meta.iter().enumerate() {
                    let r = start_row + (idx as u32) + 1;
                    if r > 100_000 {
                        break;
                    }
                    let hidden = rm.get("hiddenByUser").and_then(Value::as_bool).unwrap_or(false);
                    if hidden {
                        heights.insert(r, 0);
                    } else if let Some(px) = rm.get("pixelSize").and_then(Value::as_u64) {
                        if px != 21 {
                            heights.insert(r, (px as u32).clamp(1, 545));
                        }
                    }
                }
            }

            if let Some(rows) = block.get("rowData").and_then(Value::as_array) {
                for (r_offset, row_obj) in rows.iter().enumerate() {
                    let r = start_row + (r_offset as u32) + 1;
                    if r > 100_000 {
                        break;
                    }
                    let Some(vals) = row_obj.get("values").and_then(Value::as_array) else {
                        continue;
                    };
                    for (c_offset, cell_val) in vals.iter().enumerate() {
                        let c = start_col + (c_offset as u32) + 1;
                        if c > 512 {
                            break;
                        }
                        if let Some(parsed_cell) = parse_cell_from_google(cell_val) {
                            max_row = max_row.max(r);
                            max_col = max_col.max(c);
                            cells.insert(cell_addr(r, c), parsed_cell);
                        }
                    }
                }
            }
        }
    }

    // Trim widths/heights beyond reasonable display range so empty trailing grid metadata stays lean.
    let keep_col = max_col.max(8);
    widths.retain(|&c, _| c <= keep_col);
    heights.retain(|&r, &mut h| r <= max_row || h == 0);

    if let Ok(mut guard) = session.sheets.lock() {
        guard.insert(
            gid,
            SheetTracker {
                title: actual_name.clone(),
                row_count: grid_rows.max(max_row),
                col_count: grid_cols.max(max_col),
            },
        );
    }

    Ok(GoogleSheetGrid {
        id: format!("gid:{gid}"),
        gid,
        name: actual_name,
        color,
        max_row,
        max_col,
        grid_rows: grid_rows.max(max_row),
        grid_cols: grid_cols.max(max_col),
        cells,
        widths,
        heights,
        merges,
        protected: false,
    })
}

pub fn to_extended_value(raw: &str, formula: bool) -> Option<Value> {
    if raw.is_empty() {
        return None;
    }
    if formula || (raw.starts_with('=') && raw.len() > 1) {
        return Some(json!({ "formulaValue": raw }));
    }
    if let Some(stripped) = raw.strip_prefix('\'') {
        return Some(json!({ "stringValue": stripped }));
    }
    if let Some(num) = parse_plain_json_number(raw) {
        return Some(json!({ "numberValue": num }));
    }
    Some(json!({ "stringValue": raw }))
}

pub fn parse_plain_json_number(s: &str) -> Option<f64> {
    if s.is_empty() || s.len() > 15 {
        return None;
    }
    let body = s.strip_prefix('-').unwrap_or(s);
    if body.is_empty() {
        return None;
    }
    let (int_part, frac_part) = match body.split_once('.') {
        Some((i, f)) => (i, Some(f)),
        None => (body, None),
    };
    if int_part.is_empty() || !int_part.chars().all(|c| c.is_ascii_digit()) {
        return None;
    }
    if int_part.len() > 1 && int_part.starts_with('0') {
        return None;
    }
    if let Some(frac) = frac_part {
        if frac.is_empty() || !frac.chars().all(|c| c.is_ascii_digit()) {
            return None;
        }
    }
    let parsed: f64 = s.parse().ok()?;
    parsed.is_finite().then_some(parsed)
}

fn build_cell_patch_request(gid: i64, patch: &GoogleCellPatch) -> Option<Value> {
    let mut cell_data = serde_json::Map::new();
    let mut fields: Vec<&'static str> = Vec::new();

    if patch.has_value {
        fields.push("userEnteredValue");
        if let Some(ev) = to_extended_value(&patch.value, patch.formula) {
            cell_data.insert("userEnteredValue".into(), ev);
        }
    }

    if patch.has_note {
        fields.push("note");
        cell_data.insert("note".into(), json!(patch.note));
    }

    if let Some(ref fmt) = patch.format {
        let mut user_fmt = serde_json::Map::new();
        let mut text_fmt = serde_json::Map::new();

        if let Some(ref font) = fmt.font {
            text_fmt.insert("fontFamily".into(), json!(font));
            fields.push("userEnteredFormat.textFormat.fontFamily");
        }
        if let Some(size) = fmt.size {
            text_fmt.insert("fontSize".into(), json!(size.round() as i32));
            fields.push("userEnteredFormat.textFormat.fontSize");
        }
        if let Some(bold) = fmt.bold {
            text_fmt.insert("bold".into(), json!(bold));
            fields.push("userEnteredFormat.textFormat.bold");
        }
        if let Some(italic) = fmt.italic {
            text_fmt.insert("italic".into(), json!(italic));
            fields.push("userEnteredFormat.textFormat.italic");
        }
        if let Some(underline) = fmt.underline {
            text_fmt.insert("underline".into(), json!(underline));
            fields.push("userEnteredFormat.textFormat.underline");
        }
        if let Some(ref color) = fmt.color {
            fields.push("userEnteredFormat.textFormat.foregroundColor");
            if let Some(rgb) = hex_to_rgb_json(color) {
                text_fmt.insert("foregroundColor".into(), rgb);
            }
        }
        if !text_fmt.is_empty() {
            user_fmt.insert("textFormat".into(), Value::Object(text_fmt));
        }
        if let Some(ref fill) = fmt.fill {
            fields.push("userEnteredFormat.backgroundColor");
            if fill.is_empty() {
                user_fmt.insert(
                    "backgroundColor".into(),
                    json!({ "red": 1.0, "green": 1.0, "blue": 1.0 }),
                );
            } else if let Some(rgb) = hex_to_rgb_json(fill) {
                user_fmt.insert("backgroundColor".into(), rgb);
            }
        }
        if let Some(ref align) = fmt.align {
            let g_align = match align.as_str() {
                "center" => "CENTER",
                "right" => "RIGHT",
                _ => "LEFT",
            };
            user_fmt.insert("horizontalAlignment".into(), json!(g_align));
            fields.push("userEnteredFormat.horizontalAlignment");
        }
        if let Some(ref valign) = fmt.valign {
            let g_valign = match valign.as_str() {
                "top" => "TOP",
                "bottom" => "BOTTOM",
                _ => "MIDDLE",
            };
            user_fmt.insert("verticalAlignment".into(), json!(g_valign));
            fields.push("userEnteredFormat.verticalAlignment");
        }
        if let Some(wrap) = fmt.wrap {
            user_fmt.insert(
                "wrapStrategy".into(),
                json!(if wrap { "WRAP" } else { "CLIP" }),
            );
            fields.push("userEnteredFormat.wrapStrategy");
        }
        if !user_fmt.is_empty() {
            cell_data.insert("userEnteredFormat".into(), Value::Object(user_fmt));
        }
    }

    if fields.is_empty() {
        return None;
    }

    let r0 = patch.r.saturating_sub(1);
    let c0 = patch.c.saturating_sub(1);
    Some(json!({
        "updateCells": {
            "range": {
                "sheetId": gid,
                "startRowIndex": r0,
                "endRowIndex": r0 + 1,
                "startColumnIndex": c0,
                "endColumnIndex": c0 + 1,
            },
            "rows": [{ "values": [Value::Object(cell_data)] }],
            "fields": fields.join(","),
        }
    }))
}

fn safe_catalog_title_merge_rows(
    values_rows: Option<&[Value]>,
    existing_merges: &[GoogleMergeRange],
    sheet_name: &str,
) -> (Vec<u32>, Vec<String>) {
    let mut merge_rows = Vec::new();
    let mut warnings = Vec::new();
    for row_num in 1..=3 {
        let overlaps: Vec<&GoogleMergeRange> = existing_merges
            .iter()
            .filter(|m| m.r1 <= row_num && m.r2 >= row_num && m.c1 <= 7 && m.c2 >= 1)
            .collect();
        if overlaps.len() == 1
            && overlaps[0].r1 == row_num
            && overlaps[0].r2 == row_num
            && overlaps[0].c1 == 1
            && overlaps[0].c2 == 7
        {
            continue;
        }
        if !overlaps.is_empty() {
            warnings.push(format!(
                "{sheet_name}: Không gộp A{row_num}:G{row_num} vì vùng gộp chồng lấn."
            ));
            continue;
        }
        let mut blocking_col: Option<char> = None;
        if let Some(cells) = values_rows
            .and_then(|rows| rows.get((row_num - 1) as usize))
            .and_then(Value::as_array)
        {
            for c_idx in 1..7 {
                let populated = cells.get(c_idx).is_some_and(|cell| match cell {
                    Value::Null => false,
                    Value::String(s) => !s.is_empty(),
                    _ => true,
                });
                if populated {
                    blocking_col = Some((b'A' + (c_idx as u8)) as char);
                    break;
                }
            }
        }
        if let Some(col_letter) = blocking_col {
            warnings.push(format!(
                "{sheet_name}: Không gộp A{row_num}:G{row_num} vì ô {col_letter}{row_num} có dữ liệu."
            ));
        } else {
            merge_rows.push(row_num);
        }
    }
    (merge_rows, warnings)
}

fn safe_push_title_merge_rows(
    cells: &HashMap<String, GoogleCellView>,
    merges: &[GoogleMergeRange],
    max_r: u32,
) -> Vec<u32> {
    let mut out = Vec::new();
    for row_num in 1..=3.min(max_r) {
        let overlaps: Vec<&GoogleMergeRange> = merges
            .iter()
            .filter(|m| m.r1 <= row_num && m.r2 >= row_num && m.c1 <= 7 && m.c2 >= 1)
            .collect();
        if !overlaps.is_empty() {
            continue;
        }
        let blocked = (2..=7u32).any(|c| {
            let col_letter = (b'A' + ((c - 1) as u8)) as char;
            let addr_key = format!("{col_letter}{row_num}");
            cells.get(&addr_key).is_some_and(|cell| {
                cell.formula
                    || !cell.raw.is_empty()
                    || !cell.text.is_empty()
                    || cell.note.as_deref().is_some_and(|n| !n.is_empty())
            })
        });
        if !blocked {
            out.push(row_num);
        }
    }
    out
}

fn append_format_catalog_requests(
    pending_requests: &mut Vec<Value>,
    gid: i64,
    last_row: u32,
    options: &GoogleCatalogFormatOptions,
    col_count: u32,
    merge_rows: &[u32],
) {
    let range = |start: u32, end: u32| {
        json!({
            "sheetId": gid,
            "startRowIndex": start,
            "endRowIndex": end,
            "startColumnIndex": 0,
            "endColumnIndex": 7
        })
    };
    for &row_num in merge_rows {
        if (1..=3).contains(&row_num) && row_num <= last_row {
            pending_requests.push(json!({
                "mergeCells": {
                    "range": range(row_num - 1, row_num),
                    "mergeType": "MERGE_ALL"
                }
            }));
        }
    }
    pending_requests.push(json!({
        "repeatCell": {
            "range": range(0, last_row),
            "cell": {
                "userEnteredFormat": {
                    "textFormat": { "fontFamily": "Times New Roman", "fontSize": 15 },
                    "horizontalAlignment": "CENTER",
                    "verticalAlignment": "MIDDLE",
                    "wrapStrategy": "WRAP"
                }
            },
            "fields": "userEnteredFormat.textFormat.fontFamily,userEnteredFormat.textFormat.fontSize,userEnteredFormat.horizontalAlignment,userEnteredFormat.verticalAlignment,userEnteredFormat.wrapStrategy"
        }
    }));
    if options.black_text {
        pending_requests.push(json!({
            "repeatCell": {
                "range": range(0, last_row),
                "cell": { "userEnteredFormat": { "textFormat": { "foregroundColorStyle": { "rgbColor": { "red": 0, "green": 0, "blue": 0 } } } } },
                "fields": "userEnteredFormat.textFormat.foregroundColorStyle"
            }
        }));
    }
    if options.white_background {
        pending_requests.push(json!({
            "repeatCell": {
                "range": range(0, last_row),
                "cell": { "userEnteredFormat": { "backgroundColorStyle": { "rgbColor": { "red": 1, "green": 1, "blue": 1 } } } },
                "fields": "userEnteredFormat.backgroundColorStyle"
            }
        }));
    }
    if options.clear_notes && last_row >= 5 {
        pending_requests.push(json!({
            "updateCells": {
                "range": {
                    "sheetId": gid,
                    "startRowIndex": 4,
                    "endRowIndex": last_row,
                    "startColumnIndex": 6,
                    "endColumnIndex": 7
                },
                "fields": "userEnteredValue"
            }
        }));
    }
    for (start, end, bold) in [(0, 4, true), (4, last_row, false)] {
        if start < end {
            pending_requests.push(json!({
                "repeatCell": {
                    "range": range(start, end),
                    "cell": { "userEnteredFormat": { "textFormat": { "bold": bold } } },
                    "fields": "userEnteredFormat.textFormat.bold"
                }
            }));
        }
    }
    for (start, end, border) in [
        (0, 3, json!({ "style": "NONE" })),
        (
            3,
            last_row,
            json!({ "style": "SOLID", "color": { "red": 0, "green": 0, "blue": 0 } }),
        ),
    ] {
        pending_requests.push(json!({
            "updateBorders": {
                "range": range(start, end),
                "top": border,
                "bottom": border,
                "left": border,
                "right": border,
                "innerHorizontal": border,
                "innerVertical": border
            }
        }));
    }
    for (column, width) in [46, 140, 100, 310, 110, 75, 70].into_iter().enumerate() {
        pending_requests.push(json!({
            "updateDimensionProperties": {
                "range": {
                    "sheetId": gid,
                    "dimension": "COLUMNS",
                    "startIndex": column,
                    "endIndex": column + 1
                },
                "properties": { "pixelSize": width },
                "fields": "pixelSize"
            }
        }));
    }
    if col_count >= 8 {
        if let Some(mode) = options.extra_cols.as_deref() {
            if mode == "hide" || mode == "show" {
                pending_requests.push(json!({
                    "updateDimensionProperties": {
                        "range": {
                            "sheetId": gid,
                            "dimension": "COLUMNS",
                            "startIndex": 7,
                            "endIndex": col_count
                        },
                        "properties": { "hiddenByUser": mode == "hide" },
                        "fields": "hiddenByUser"
                    }
                }));
            }
        }
    }
    pending_requests.push(json!({
        "autoResizeDimensions": {
            "dimensions": {
                "sheetId": gid,
                "dimension": "ROWS",
                "startIndex": 0,
                "endIndex": last_row
            }
        }
    }));
}

#[cfg(test)]
#[test]
fn catalog_black_text_request_is_opt_in_and_scoped() {
    let mut normal = Vec::new();
    let default_opts = GoogleCatalogFormatOptions::default();
    append_format_catalog_requests(&mut normal, 12, 20, &default_opts, 10, &[1, 2, 3]);
    assert!(!normal.iter().any(|r| r.to_string().contains("foregroundColorStyle")));
    let merge_count = normal.iter().filter(|r| r.get("mergeCells").is_some()).count();
    assert_eq!(merge_count, 3);
    let resize = normal.iter().find(|r| r.get("autoResizeDimensions").is_some()).unwrap();
    assert_eq!(resize["autoResizeDimensions"]["dimensions"]["startIndex"], 0);
    assert_eq!(resize["autoResizeDimensions"]["dimensions"]["endIndex"], 20);
    let mut black = Vec::new();
    let full_opts = GoogleCatalogFormatOptions {
        black_text: true,
        white_background: true,
        clear_notes: true,
        extra_cols: Some("hide".into()),
    };
    append_format_catalog_requests(&mut black, 12, 20, &full_opts, 10, &[]);
    let request = black.iter().find(|r| r.to_string().contains("foregroundColorStyle")).unwrap();
    assert_eq!(request["repeatCell"]["range"]["sheetId"], 12);
    assert_eq!(request["repeatCell"]["range"]["endRowIndex"], 20);
    assert_eq!(request["repeatCell"]["range"]["endColumnIndex"], 7);
    assert!(black.iter().any(|r| r.to_string().contains("backgroundColorStyle")));
    let clear = black.iter().find(|r| r.get("updateCells").is_some()).unwrap();
    assert_eq!(clear["updateCells"]["range"]["startRowIndex"], 4);
    assert_eq!(clear["updateCells"]["range"]["startColumnIndex"], 6);
    assert_eq!(clear["updateCells"]["range"]["endColumnIndex"], 7);
    let hide = black.iter().find(|r| {
        r.get("updateDimensionProperties")
            .and_then(|u| u["properties"]["hiddenByUser"].as_bool())
            == Some(true)
    }).unwrap();
    assert_eq!(hide["updateDimensionProperties"]["range"]["startIndex"], 7);
    assert_eq!(hide["updateDimensionProperties"]["range"]["endIndex"], 10);
}

#[cfg(test)]
#[test]
fn safe_catalog_title_merge_rows_skips_populated_or_conflicting_merges() {
    let rows = vec![
        json!(["MỤC LỤC"]),
        json!(["Số HS", "Giữ lại B2"]),
        json!(["Năm 2026"]),
    ];
    let existing = vec![
        GoogleMergeRange { r1: 3, c1: 1, r2: 3, c2: 4 },
    ];
    let (merge_rows, warnings) = safe_catalog_title_merge_rows(Some(&rows), &existing, "4-57-1");
    assert_eq!(merge_rows, vec![1]);
    assert_eq!(warnings.len(), 2);
    assert!(warnings[0].contains("B2"));
    assert!(warnings[1].contains("chồng lấn"));
}

#[cfg(test)]
#[test]
fn safe_push_title_merge_rows_respects_values_notes_and_merges() {
    let mut cells = HashMap::new();
    cells.insert(
        "A1".into(),
        GoogleCellView {
            text: "MỤC LỤC".into(),
            raw: "MỤC LỤC".into(),
            formula: false,
            style: GoogleCellStyle::default(),
            note: None,
        },
    );
    cells.insert(
        "D2".into(),
        GoogleCellView {
            text: String::new(),
            raw: String::new(),
            formula: false,
            style: GoogleCellStyle::default(),
            note: Some("Giữ ghi chú".into()),
        },
    );
    let merges = vec![GoogleMergeRange { r1: 3, c1: 1, r2: 3, c2: 7 }];
    assert_eq!(safe_push_title_merge_rows(&cells, &merges, 10), vec![1]);
}

struct CatalogSheetInfo {
    id: String,
    gid: i64,
    name: String,
    row_count: u32,
    col_count: u32,
    merges: Vec<GoogleMergeRange>,
    protected: bool,
}

fn sheet_has_whole_protection(sheet_val: &Value) -> bool {
    sheet_val
        .get("protectedRanges")
        .and_then(Value::as_array)
        .is_some_and(|arr| {
            arr.iter().any(|pr| {
                let warning_only = pr.get("warningOnly").and_then(Value::as_bool).unwrap_or(false);
                if warning_only {
                    return false;
                }
                let has_exceptions = pr
                    .get("unprotectedRanges")
                    .and_then(Value::as_array)
                    .is_some_and(|u| !u.is_empty());
                if has_exceptions {
                    return false;
                }
                match pr.get("range") {
                    None => true,
                    Some(range) => {
                        range.get("startColumnIndex").is_none()
                            && range.get("endColumnIndex").is_none()
                            && range.get("startRowIndex").is_none()
                            && range.get("endRowIndex").is_none()
                    }
                }
            })
        })
}

pub fn format_catalog_many(
    session_id: &str,
    sheet_ids: Vec<String>,
    options: GoogleCatalogFormatOptions,
    recent: &RecentStore,
    auth: &GoogleAuthState,
    registry: &GoogleRegistry,
) -> Res<GoogleCatalogBatchResult> {
    format_catalog_many_with_base(
        session_id,
        sheet_ids,
        options,
        recent,
        auth,
        registry,
        SHEETS_API_BASE,
        DEFAULT_RETRY_DELAYS_MS,
        Duration::from_millis(400),
        Duration::from_millis(800),
    )
}

fn fetch_catalog_sheet_map(
    session: &GoogleSession,
    token: &str,
    email: &str,
    sheets_api_base: &str,
    retry_delays_ms: &[u64],
) -> Res<HashMap<String, CatalogSheetInfo>> {
    let meta_fields = encode_uri_component(
        "sheets(properties(sheetId,title,hidden,sheetType,gridProperties(rowCount,columnCount)),merges,protectedRanges)",
    );
    let meta_url = format!(
        "{sheets_api_base}/{}?includeGridData=false&fields={meta_fields}",
        session.spreadsheet_id
    );
    let meta_data = api_get_with_delays(&meta_url, token, email, retry_delays_ms)?;

    let mut trackers: HashMap<i64, SheetTracker> = HashMap::new();
    let mut sheet_by_id: HashMap<String, CatalogSheetInfo> = HashMap::new();
    if let Some(arr) = meta_data.get("sheets").and_then(Value::as_array) {
        for item in arr {
            let Some(props) = item.get("properties") else { continue };
            let sheet_type = props
                .get("sheetType")
                .and_then(Value::as_str)
                .unwrap_or("GRID");
            if sheet_type != "GRID" {
                continue;
            }
            let gid = props.get("sheetId").and_then(Value::as_i64).unwrap_or(0);
            let name = props
                .get("title")
                .and_then(Value::as_str)
                .unwrap_or("Sheet")
                .to_string();
            let hidden = props.get("hidden").and_then(Value::as_bool).unwrap_or(false);
            let grid = props.get("gridProperties");
            let row_count = grid
                .and_then(|g| g.get("rowCount"))
                .and_then(Value::as_u64)
                .unwrap_or(1000)
                .max(1) as u32;
            let col_count = grid
                .and_then(|g| g.get("columnCount"))
                .and_then(Value::as_u64)
                .unwrap_or(26)
                .max(1) as u32;
            trackers.insert(
                gid,
                SheetTracker {
                    title: name.clone(),
                    row_count,
                    col_count,
                },
            );
            if hidden {
                continue;
            }
            let mut merges = Vec::new();
            if let Some(merge_arr) = item.get("merges").and_then(Value::as_array) {
                for m in merge_arr {
                    let sr = m.get("startRowIndex").and_then(Value::as_u64).unwrap_or(0) as u32;
                    let er = m.get("endRowIndex").and_then(Value::as_u64).unwrap_or(0) as u32;
                    let sc = m.get("startColumnIndex").and_then(Value::as_u64).unwrap_or(0) as u32;
                    let ec = m.get("endColumnIndex").and_then(Value::as_u64).unwrap_or(0) as u32;
                    if er > sr && ec > sc && er <= 100_000 && ec <= 512 {
                        merges.push(GoogleMergeRange {
                            r1: sr + 1,
                            c1: sc + 1,
                            r2: er,
                            c2: ec,
                        });
                    }
                }
            }
            let id = format!("gid:{gid}");
            sheet_by_id.insert(
                id.clone(),
                CatalogSheetInfo {
                    id,
                    gid,
                    name,
                    row_count,
                    col_count,
                    merges,
                    protected: sheet_has_whole_protection(item),
                },
            );
        }
    }

    if let Ok(mut guard) = session.sheets.lock() {
        *guard = trackers;
    }

    Ok(sheet_by_id)
}

#[allow(clippy::too_many_arguments)]
fn format_catalog_many_with_base(
    session_id: &str,
    sheet_ids: Vec<String>,
    options: GoogleCatalogFormatOptions,
    recent: &RecentStore,
    auth: &GoogleAuthState,
    registry: &GoogleRegistry,
    sheets_api_base: &str,
    retry_delays_ms: &[u64],
    read_pause: Duration,
    write_pause: Duration,
) -> Res<GoogleCatalogBatchResult> {
    let session = {
        let guard = registry
            .0
            .lock()
            .map_err(|_| "Phiên Google Sheets bị gián đoạn.".to_string())?;
        guard
            .get(session_id)
            .cloned()
            .ok_or("Phiên Google Sheets đã đóng. Hãy mở lại bảng tính.")?
    };

    if sheet_ids.is_empty() {
        return Ok(GoogleCatalogBatchResult {
            formatted_count: 0,
            formatted_sheets: Vec::new(),
            warnings: Vec::new(),
        });
    }

    let (token, email) = obtain_access_token(recent, auth)?;
    let sheet_by_id =
        fetch_catalog_sheet_map(&session, &token, &email, sheets_api_base, retry_delays_ms)?;

    let mut seen = std::collections::HashSet::new();
    let mut warnings = Vec::new();
    let mut candidates: Vec<&CatalogSheetInfo> = Vec::new();
    for raw_id in sheet_ids {
        if !seen.insert(raw_id.clone()) {
            continue;
        }
        let Some(info) = sheet_by_id.get(&raw_id) else { continue };
        if info.protected {
            warnings.push(format!("{}: đang được bảo vệ, bỏ qua.", info.name));
            continue;
        }
        if info.col_count < 7 || info.row_count < 4 {
            warnings.push(format!(
                "{}: cần ít nhất 7 cột và 4 hàng, bỏ qua.",
                info.name
            ));
            continue;
        }
        candidates.push(info);
    }

    const READ_BATCH_SIZE: usize = 25;
    let mut ready: Vec<(&CatalogSheetInfo, u32, Vec<u32>)> = Vec::new();
    let read_chunks: Vec<&[&CatalogSheetInfo]> = candidates.chunks(READ_BATCH_SIZE).collect();
    for (chunk_idx, chunk) in read_chunks.iter().enumerate() {
        if chunk_idx > 0 && !read_pause.is_zero() {
            std::thread::sleep(read_pause);
        }
        let mut ranges_query = String::new();
        for info in *chunk {
            let a1 = format!("{}!A1:G", quote_a1_sheet(&info.name));
            ranges_query.push_str("&ranges=");
            ranges_query.push_str(&encode_uri_component(&a1));
        }
        let read_url = format!(
            "{sheets_api_base}/{}/values:batchGet?majorDimension=ROWS&valueRenderOption=FORMULA{ranges_query}",
            session.spreadsheet_id
        );
        let resp = api_get_with_delays(&read_url, &token, &email, retry_delays_ms)?;
        let value_ranges = resp
            .get("valueRanges")
            .and_then(Value::as_array)
            .map(Vec::as_slice)
            .unwrap_or(&[]);

        for (idx, info) in chunk.iter().enumerate() {
            let mut last_row: u32 = 4;
            let rows_opt = value_ranges
                .get(idx)
                .and_then(|vr| vr.get("values"))
                .and_then(Value::as_array);
            if let Some(rows) = rows_opt {
                for (r_idx, row_val) in rows.iter().enumerate() {
                    let row_num = (r_idx as u32) + 1;
                    let populated = row_val.as_array().is_some_and(|cells| {
                        cells.iter().take(7).any(|cell| match cell {
                            Value::Null => false,
                            Value::String(s) => !s.is_empty(),
                            _ => true,
                        })
                    });
                    if populated {
                        last_row = last_row.max(row_num);
                    }
                }
            }
            if last_row > info.row_count || last_row > 7142 {
                warnings.push(format!(
                    "{}: vùng định dạng vượt giới hạn 50.000 ô, bỏ qua.",
                    info.name
                ));
                continue;
            }
            if info
                .merges
                .iter()
                .any(|m| m.c1 <= 7 && m.c2 > 7 && m.r1 <= last_row)
            {
                warnings.push(format!("{}: có vùng gộp giao cột H, bỏ qua.", info.name));
                continue;
            }
            let (merge_rows, merge_warnings) = safe_catalog_title_merge_rows(
                rows_opt.map(Vec::as_slice),
                &info.merges,
                &info.name,
            );
            warnings.extend(merge_warnings);
            ready.push((info, last_row, merge_rows));
        }
    }

    const WRITE_BATCH_SIZE: usize = 15;
    let batch_url = format!("{sheets_api_base}/{}:batchUpdate", session.spreadsheet_id);
    let mut formatted_sheets = Vec::with_capacity(ready.len());
    let write_chunks: Vec<&[(&CatalogSheetInfo, u32, Vec<u32>)]> =
        ready.chunks(WRITE_BATCH_SIZE).collect();
    for (chunk_idx, chunk) in write_chunks.iter().enumerate() {
        if chunk_idx > 0 && !write_pause.is_zero() {
            std::thread::sleep(write_pause);
        }
        let mut reqs = Vec::with_capacity(chunk.len() * 20);
        for (info, last_row, merge_rows) in *chunk {
            append_format_catalog_requests(
                &mut reqs,
                info.gid,
                *last_row,
                &options,
                info.col_count,
                merge_rows,
            );
        }
        api_post_with_delays(
            &batch_url,
            &token,
            &email,
            &json!({ "requests": reqs }),
            retry_delays_ms,
        )?;
        for (info, last_row, _) in *chunk {
            formatted_sheets.push(GoogleCatalogFormattedSheet {
                id: info.id.clone(),
                last_row: *last_row,
            });
        }
    }

    Ok(GoogleCatalogBatchResult {
        formatted_count: formatted_sheets.len(),
        formatted_sheets,
        warnings,
    })
}

fn value_trimmed_text(val: &Value) -> String {
    match val {
        Value::String(s) => s.trim().to_string(),
        Value::Number(n) => {
            if let Some(f) = n.as_f64() {
                if f.fract() == 0.0 && f.abs() < (i64::MAX as f64) {
                    return format!("{}", f as i64);
                }
            }
            n.to_string()
        }
        Value::Bool(b) => if *b { "TRUE".into() } else { "FALSE".into() },
        _ => String::new(),
    }
}

fn detect_catalog_header_row(rows: &[Value]) -> Option<usize> {
    let head_rows = rows.len().min(20);
    for (idx, row) in rows.iter().take(head_rows).enumerate() {
        let Some(cells) = row.as_array() else { continue };
        let c1 = cells
            .first()
            .map(value_trimmed_text)
            .unwrap_or_default()
            .to_lowercase();
        let compact: String = c1.split_whitespace().collect::<Vec<_>>().join(" ");
        if compact == "stt" || compact == "số thứ tự" {
            return Some(idx);
        }
    }
    for (idx, row) in rows.iter().take(head_rows).enumerate() {
        let Some(cells) = row.as_array() else { continue };
        for cell in cells.iter().skip(1).take(11) {
            let low = value_trimmed_text(cell).to_lowercase();
            if low.contains("ký hiệu")
                || low.contains("trích yếu")
                || low.contains("ngày tháng")
                || low.contains("tờ số")
                || low.contains("trang số")
            {
                return Some(idx);
            }
        }
    }
    None
}

pub fn renumber_stt_many(
    session_id: &str,
    sheet_ids: Vec<String>,
    recent: &RecentStore,
    auth: &GoogleAuthState,
    registry: &GoogleRegistry,
) -> Res<GoogleRenumberSttResult> {
    renumber_stt_many_with_base(
        session_id,
        sheet_ids,
        recent,
        auth,
        registry,
        SHEETS_API_BASE,
        DEFAULT_RETRY_DELAYS_MS,
        Duration::from_millis(400),
        Duration::from_millis(600),
    )
}

#[allow(clippy::too_many_arguments)]
fn renumber_stt_many_with_base(
    session_id: &str,
    sheet_ids: Vec<String>,
    recent: &RecentStore,
    auth: &GoogleAuthState,
    registry: &GoogleRegistry,
    sheets_api_base: &str,
    retry_delays_ms: &[u64],
    read_pause: Duration,
    write_pause: Duration,
) -> Res<GoogleRenumberSttResult> {
    let session = {
        let guard = registry
            .0
            .lock()
            .map_err(|_| "Phiên Google Sheets bị gián đoạn.".to_string())?;
        guard
            .get(session_id)
            .cloned()
            .ok_or("Phiên Google Sheets đã đóng. Hãy mở lại bảng tính.")?
    };

    if sheet_ids.is_empty() {
        return Ok(GoogleRenumberSttResult {
            updated_sheet_count: 0,
            updated_cell_count: 0,
            updated_sheets: Vec::new(),
            warnings: Vec::new(),
        });
    }

    let (token, email) = obtain_access_token(recent, auth)?;
    let sheet_by_id =
        fetch_catalog_sheet_map(&session, &token, &email, sheets_api_base, retry_delays_ms)?;

    let mut seen = std::collections::HashSet::new();
    let mut warnings = Vec::new();
    let mut candidates: Vec<&CatalogSheetInfo> = Vec::new();
    for raw_id in sheet_ids {
        if !seen.insert(raw_id.clone()) {
            continue;
        }
        let Some(info) = sheet_by_id.get(&raw_id) else { continue };
        if info.protected {
            warnings.push(format!("{}: đang được bảo vệ, bỏ qua.", info.name));
            continue;
        }
        candidates.push(info);
    }

    const READ_BATCH_SIZE: usize = 25;
    let mut pending_requests: Vec<Value> = Vec::new();
    let mut updated_sheets: Vec<GoogleRenumberSttSheetResult> = Vec::new();
    let mut updated_cell_count: usize = 0;

    let read_chunks: Vec<&[&CatalogSheetInfo]> = candidates.chunks(READ_BATCH_SIZE).collect();
    for (chunk_idx, chunk) in read_chunks.iter().enumerate() {
        if chunk_idx > 0 && !read_pause.is_zero() {
            std::thread::sleep(read_pause);
        }
        let mut ranges_query = String::new();
        for info in *chunk {
            let a1 = format!("{}!A1:F", quote_a1_sheet(&info.name));
            ranges_query.push_str("&ranges=");
            ranges_query.push_str(&encode_uri_component(&a1));
        }
        let read_url = format!(
            "{sheets_api_base}/{}/values:batchGet?majorDimension=ROWS&valueRenderOption=FORMULA{ranges_query}",
            session.spreadsheet_id
        );
        let resp = api_get_with_delays(&read_url, &token, &email, retry_delays_ms)?;
        let value_ranges = resp
            .get("valueRanges")
            .and_then(Value::as_array)
            .map(Vec::as_slice)
            .unwrap_or(&[]);

        for (idx, info) in chunk.iter().enumerate() {
            let Some(rows) = value_ranges
                .get(idx)
                .and_then(|vr| vr.get("values"))
                .and_then(Value::as_array)
            else {
                warnings.push(format!("{}: sheet trống, bỏ qua.", info.name));
                continue;
            };
            let Some(header_idx) = detect_catalog_header_row(rows) else {
                warnings.push(format!("{}: không tìm thấy dòng tiêu đề STT, bỏ qua.", info.name));
                continue;
            };

            let mut data_rows: Vec<(u32, String)> = Vec::new();
            for (r_idx, row_val) in rows.iter().enumerate().skip(header_idx + 1) {
                let row_num = (r_idx as u32) + 1;
                let Some(cells) = row_val.as_array() else { continue };
                let has_value = cells
                    .iter()
                    .take(6)
                    .any(|c| !value_trimmed_text(c).is_empty());
                if has_value {
                    let cur_a = cells.first().map(value_trimmed_text).unwrap_or_default();
                    data_rows.push((row_num, cur_a));
                }
            }

            let mut sheet_changes: Vec<GoogleRenumberSttChange> = Vec::new();
            for (seq_idx, (row_num, cur_a)) in data_rows.iter().enumerate() {
                let covered = info.merges.iter().any(|m| {
                    *row_num >= m.r1
                        && *row_num <= m.r2
                        && 1 >= m.c1
                        && 1 <= m.c2
                        && (*row_num != m.r1 || 1 != m.c1)
                });
                if covered {
                    continue;
                }
                let expected = (seq_idx + 1).to_string();
                if cur_a.starts_with('=') || cur_a != &expected {
                    let patch = GoogleCellPatch {
                        r: *row_num,
                        c: 1,
                        has_value: true,
                        value: expected.clone(),
                        formula: false,
                        format: None,
                        has_note: false,
                        note: String::new(),
                    };
                    if let Some(req) = build_cell_patch_request(info.gid, &patch) {
                        pending_requests.push(req);
                        sheet_changes.push(GoogleRenumberSttChange {
                            r: *row_num,
                            c: 1,
                            value: expected,
                        });
                    }
                }
            }

            if !sheet_changes.is_empty() {
                updated_cell_count += sheet_changes.len();
                updated_sheets.push(GoogleRenumberSttSheetResult {
                    id: info.id.clone(),
                    changes: sheet_changes,
                });
            }
        }
    }

    if !pending_requests.is_empty() {
        let batch_url = format!("{sheets_api_base}/{}:batchUpdate", session.spreadsheet_id);
        let chunks: Vec<&[Value]> = pending_requests.chunks(350).collect();
        for (chunk_idx, chunk) in chunks.iter().enumerate() {
            if chunk_idx > 0 && !write_pause.is_zero() {
                std::thread::sleep(write_pause);
            }
            api_post_with_delays(
                &batch_url,
                &token,
                &email,
                &json!({ "requests": chunk }),
                retry_delays_ms,
            )?;
        }
    }

    Ok(GoogleRenumberSttResult {
        updated_sheet_count: updated_sheets.len(),
        updated_cell_count,
        updated_sheets,
        warnings,
    })
}

pub fn set_columns_visible_many(
    session_id: &str,
    sheet_ids: Vec<String>,
    cols: Vec<u32>,
    visible: bool,
    recent: &RecentStore,
    auth: &GoogleAuthState,
    registry: &GoogleRegistry,
) -> Res<GoogleColumnsVisibilityResult> {
    set_columns_visible_many_with_base(
        session_id,
        sheet_ids,
        cols,
        visible,
        recent,
        auth,
        registry,
        SHEETS_API_BASE,
        DEFAULT_RETRY_DELAYS_MS,
        Duration::from_millis(700),
    )
}

#[allow(clippy::too_many_arguments)]
fn set_columns_visible_many_with_base(
    session_id: &str,
    sheet_ids: Vec<String>,
    cols: Vec<u32>,
    visible: bool,
    recent: &RecentStore,
    auth: &GoogleAuthState,
    registry: &GoogleRegistry,
    sheets_api_base: &str,
    retry_delays_ms: &[u64],
    write_pause: Duration,
) -> Res<GoogleColumnsVisibilityResult> {
    let session = {
        let guard = registry
            .0
            .lock()
            .map_err(|_| "Phiên Google Sheets bị gián đoạn.".to_string())?;
        guard
            .get(session_id)
            .cloned()
            .ok_or("Phiên Google Sheets đã đóng. Hãy mở lại bảng tính.")?
    };

    let mut col_seen = std::collections::HashSet::new();
    let col_list: Vec<u32> = cols
        .into_iter()
        .filter(|c| (1..=512).contains(c) && col_seen.insert(*c))
        .collect();

    if sheet_ids.is_empty() || col_list.is_empty() {
        return Ok(GoogleColumnsVisibilityResult {
            updated_sheet_count: 0,
            updated_column_count: 0,
            updated_sheets: Vec::new(),
            warnings: Vec::new(),
        });
    }

    let (token, email) = obtain_access_token(recent, auth)?;
    let sheet_by_id =
        fetch_catalog_sheet_map(&session, &token, &email, sheets_api_base, retry_delays_ms)?;

    let mut seen = std::collections::HashSet::new();
    let mut warnings = Vec::new();
    let mut updated_sheets = Vec::new();
    let mut updated_column_count = 0usize;
    let mut pending_requests: Vec<Value> = Vec::new();

    for raw_id in sheet_ids {
        if !seen.insert(raw_id.clone()) {
            continue;
        }
        let Some(info) = sheet_by_id.get(&raw_id) else {
            continue;
        };
        if info.protected {
            warnings.push(format!("{}: đang được bảo vệ, bỏ qua.", info.name));
            continue;
        }
        let mut sheet_reqs: Vec<Value> = Vec::new();
        for &col in &col_list {
            if col > info.col_count {
                continue;
            }
            sheet_reqs.push(json!({
                "updateDimensionProperties": {
                    "range": {
                        "sheetId": info.gid,
                        "dimension": "COLUMNS",
                        "startIndex": col - 1,
                        "endIndex": col,
                    },
                    "properties": { "hiddenByUser": !visible },
                    "fields": "hiddenByUser",
                }
            }));
        }
        if sheet_reqs.is_empty() {
            warnings.push(format!(
                "{}: chỉ có {} cột, bỏ qua.",
                info.name, info.col_count
            ));
            continue;
        }
        updated_column_count += sheet_reqs.len();
        updated_sheets.push(info.id.clone());
        pending_requests.extend(sheet_reqs);
    }

    if !pending_requests.is_empty() {
        let batch_url = format!("{sheets_api_base}/{}:batchUpdate", session.spreadsheet_id);
        let chunks: Vec<&[Value]> = pending_requests.chunks(200).collect();
        for (chunk_idx, chunk) in chunks.iter().enumerate() {
            if chunk_idx > 0 && !write_pause.is_zero() {
                std::thread::sleep(write_pause);
            }
            api_post_with_delays(
                &batch_url,
                &token,
                &email,
                &json!({ "requests": chunk }),
                retry_delays_ms,
            )?;
        }
    }

    Ok(GoogleColumnsVisibilityResult {
        updated_sheet_count: updated_sheets.len(),
        updated_column_count,
        updated_sheets,
        warnings,
    })
}

pub fn set_tab_colors_many(
    session_id: &str,
    sheet_ids: Vec<String>,
    color: String,
    recent: &RecentStore,
    auth: &GoogleAuthState,
    registry: &GoogleRegistry,
) -> Res<GoogleTabColorBatchResult> {
    set_tab_colors_many_with_base(
        session_id,
        sheet_ids,
        &color,
        recent,
        auth,
        registry,
        SHEETS_API_BASE,
        DEFAULT_RETRY_DELAYS_MS,
    )
}

fn set_tab_colors_many_with_base(
    session_id: &str,
    sheet_ids: Vec<String>,
    color: &str,
    recent: &RecentStore,
    auth: &GoogleAuthState,
    registry: &GoogleRegistry,
    sheets_api_base: &str,
    retry_delays_ms: &[u64],
) -> Res<GoogleTabColorBatchResult> {
    let session = {
        let guard = registry
            .0
            .lock()
            .map_err(|_| "Phiên Google Sheets bị gián đoạn.".to_string())?;
        guard
            .get(session_id)
            .cloned()
            .ok_or("Phiên Google Sheets đã đóng. Hãy mở lại bảng tính.")?
    };

    let norm = color.trim();
    if !norm.is_empty() && hex_to_rgb_json(norm).is_none() {
        return Err("Màu tab không hợp lệ.".into());
    }
    if sheet_ids.is_empty() {
        return Ok(GoogleTabColorBatchResult {
            updated_ids: Vec::new(),
            unchanged_ids: Vec::new(),
        });
    }

    let (token, email) = obtain_access_token(recent, auth)?;
    let meta = fetch_spreadsheet_meta_with_base(
        &session.spreadsheet_id,
        &token,
        &email,
        sheets_api_base,
    )?;
    let target_upper = norm.to_ascii_uppercase();
    let by_id: HashMap<&str, &GoogleSheetMeta> =
        meta.sheets.iter().map(|s| (s.id.as_str(), s)).collect();

    let mut seen = std::collections::HashSet::new();
    let mut updated_ids = Vec::new();
    let mut unchanged_ids = Vec::new();
    let mut requests = Vec::new();
    let tab_color_style = if norm.is_empty() {
        json!({})
    } else {
        json!({ "rgbColor": hex_to_rgb_json(norm).unwrap() })
    };

    for raw_id in sheet_ids {
        if !seen.insert(raw_id.clone()) {
            continue;
        }
        let Some(sheet) = by_id.get(raw_id.as_str()) else {
            continue;
        };
        if sheet.color.trim().to_ascii_uppercase() == target_upper {
            unchanged_ids.push(sheet.id.clone());
            continue;
        }
        requests.push(json!({
            "updateSheetProperties": {
                "properties": {
                    "sheetId": sheet.gid,
                    "tabColorStyle": tab_color_style,
                },
                "fields": "tabColorStyle",
            }
        }));
        updated_ids.push(sheet.id.clone());
    }

    if !requests.is_empty() {
        let batch_url = format!("{sheets_api_base}/{}:batchUpdate", session.spreadsheet_id);
        for chunk in requests.chunks(400) {
            api_post_with_delays(
                &batch_url,
                &token,
                &email,
                &json!({ "requests": chunk }),
                retry_delays_ms,
            )?;
        }
    }

    Ok(GoogleTabColorBatchResult {
        updated_ids,
        unchanged_ids,
    })
}

pub fn list_target_tab_names(
    target_url_or_id: &str,
    recent: &RecentStore,
    auth: &GoogleAuthState,
) -> Res<GoogleTargetTabsResult> {
    list_target_tab_names_with_base(target_url_or_id, recent, auth, SHEETS_API_BASE)
}

fn list_target_tab_names_with_base(
    target_url_or_id: &str,
    recent: &RecentStore,
    auth: &GoogleAuthState,
    sheets_api_base: &str,
) -> Res<GoogleTargetTabsResult> {
    let (spreadsheet_id, _) = parse_spreadsheet_input(target_url_or_id)?;
    let (token, email) = obtain_access_token(recent, auth)?;
    let fields = encode_uri_component(
        "spreadsheetId,properties.title,sheets.properties(sheetId,title,hidden,sheetType)",
    );
    let url = format!("{sheets_api_base}/{spreadsheet_id}?includeGridData=false&fields={fields}");
    let resp = api_get(&url, &token, &email)?;
    let title = resp
        .get("properties")
        .and_then(|p| p.get("title"))
        .and_then(Value::as_str)
        .unwrap_or("Google Sheets")
        .to_string();
    let mut tabs = Vec::new();
    if let Some(arr) = resp.get("sheets").and_then(Value::as_array) {
        for s in arr {
            let Some(props) = s.get("properties") else { continue };
            let stype = props.get("sheetType").and_then(Value::as_str).unwrap_or("GRID");
            if stype != "GRID" {
                continue;
            }
            let gid = props.get("sheetId").and_then(Value::as_i64).unwrap_or(0);
            let name = props
                .get("title")
                .and_then(Value::as_str)
                .unwrap_or("Sheet")
                .to_string();
            let hidden = props.get("hidden").and_then(Value::as_bool).unwrap_or(false);
            tabs.push(GoogleTargetTabInfo { gid, name, hidden });
        }
    }
    Ok(GoogleTargetTabsResult {
        spreadsheet_id,
        title,
        tabs,
    })
}

fn resolve_sheet_gid(raw_id: &str, temp_map: &HashMap<String, i64>) -> Res<i64> {
    if let Some(&mapped) = temp_map.get(raw_id) {
        return Ok(mapped);
    }
    if let Some(num_str) = raw_id.strip_prefix("gid:") {
        return num_str
            .parse::<i64>()
            .map_err(|_| format!("Mã sheet không hợp lệ: {raw_id}"));
    }
    raw_id
        .parse::<i64>()
        .map_err(|_| format!("Không xác định được gid cho sheet: {raw_id}"))
}

pub fn save_sync_ops(
    session_id: &str,
    ops: Vec<GoogleSyncOp>,
    recent: &RecentStore,
    auth: &GoogleAuthState,
    registry: &GoogleRegistry,
) -> Res<GoogleSaveResult> {
    let session = {
        let guard = registry
            .0
            .lock()
            .map_err(|_| "Phiên Google Sheets bị gián đoạn.".to_string())?;
        guard
            .get(session_id)
            .cloned()
            .ok_or("Phiên Google Sheets đã đóng. Hãy mở lại bảng tính.")?
    };

    if ops.is_empty() {
        return Ok(GoogleSaveResult {
            spreadsheet_id: session.spreadsheet_id.clone(),
            title: session.title.clone(),
            new_gids: HashMap::new(),
            applied_requests: 0,
        });
    }

    let (token, email) = obtain_access_token(recent, auth)?;
    let batch_url = format!("{SHEETS_API_BASE}/{}:batchUpdate", session.spreadsheet_id);

    let mut temp_gids: HashMap<String, i64> = HashMap::new();
    let mut trackers = session
        .sheets
        .lock()
        .map_err(|_| "Phiên sheet bị gián đoạn.".to_string())?
        .clone();

    let mut pending_requests: Vec<Value> = Vec::new();
    let mut total_applied: usize = 0;

    let flush = |reqs: &mut Vec<Value>, applied: &mut usize| -> Res<()> {
        if reqs.is_empty() {
            return Ok(());
        }
        for chunk in reqs.chunks(400) {
            api_post(&batch_url, &token, &email, &json!({ "requests": chunk }))?;
            *applied += chunk.len();
        }
        reqs.clear();
        Ok(())
    };

    for op in ops {
        match op {
            GoogleSyncOp::DuplicateSheet {
                temp_id,
                source_sheet_id,
                insert_index,
                new_name,
            } => {
                flush(&mut pending_requests, &mut total_applied)?;
                let src_gid = resolve_sheet_gid(&source_sheet_id, &temp_gids)?;
                let resp = api_post(
                    &batch_url,
                    &token,
                    &email,
                    &json!({
                        "requests": [{
                            "duplicateSheet": {
                                "sourceSheetId": src_gid,
                                "insertSheetIndex": insert_index,
                                "newSheetName": new_name,
                            }
                        }]
                    }),
                )?;
                total_applied += 1;
                let new_gid = resp
                    .get("replies")
                    .and_then(Value::as_array)
                    .and_then(|r| r.first())
                    .and_then(|r| r.get("duplicateSheet"))
                    .and_then(|d| d.get("properties"))
                    .and_then(|p| p.get("sheetId"))
                    .and_then(Value::as_i64)
                    .ok_or("Google Sheets không trả về mã tab mới sau khi nhân bản.")?;
                temp_gids.insert(temp_id, new_gid);
                let inherited = trackers.get(&src_gid).cloned().unwrap_or(SheetTracker {
                    title: new_name.clone(),
                    row_count: 1000,
                    col_count: 26,
                });
                trackers.insert(
                    new_gid,
                    SheetTracker {
                        title: new_name,
                        row_count: inherited.row_count,
                        col_count: inherited.col_count,
                    },
                );
            }
            GoogleSyncOp::DeleteSheet { sheet_id } => {
                let gid = resolve_sheet_gid(&sheet_id, &temp_gids)?;
                pending_requests.push(json!({ "deleteSheet": { "sheetId": gid } }));
                trackers.remove(&gid);
            }
            GoogleSyncOp::UpdateSheetProps {
                sheet_id,
                name,
                index,
                color,
            } => {
                let gid = resolve_sheet_gid(&sheet_id, &temp_gids)?;
                let mut props = serde_json::Map::new();
                props.insert("sheetId".into(), json!(gid));
                let mut fields = Vec::new();
                if let Some(title) = name {
                    if let Some(t) = trackers.get_mut(&gid) {
                        t.title = title.clone();
                    }
                    props.insert("title".into(), json!(title));
                    fields.push("title");
                }
                if let Some(idx) = index {
                    props.insert("index".into(), json!(idx));
                    fields.push("index");
                }
                if let Some(hex) = color {
                    fields.push("tabColorStyle");
                    if hex.is_empty() {
                        props.insert("tabColorStyle".into(), json!({}));
                    } else if let Some(rgb) = hex_to_rgb_json(&hex) {
                        props.insert("tabColorStyle".into(), json!({ "rgbColor": rgb }));
                    }
                }
                if !fields.is_empty() {
                    pending_requests.push(json!({
                        "updateSheetProperties": {
                            "properties": Value::Object(props),
                            "fields": fields.join(","),
                        }
                    }));
                }
            }
            GoogleSyncOp::InsertDimension {
                sheet_id,
                dimension,
                start_index,
                count,
                inherit_from_before,
            } => {
                let gid = resolve_sheet_gid(&sheet_id, &temp_gids)?;
                if let Some(t) = trackers.get_mut(&gid) {
                    if dimension == "ROWS" {
                        t.row_count = t.row_count.saturating_add(count);
                    } else {
                        t.col_count = t.col_count.saturating_add(count);
                    }
                }
                pending_requests.push(json!({
                    "insertDimension": {
                        "range": {
                            "sheetId": gid,
                            "dimension": dimension,
                            "startIndex": start_index,
                            "endIndex": start_index + count,
                        },
                        "inheritFromBefore": inherit_from_before && start_index > 0,
                    }
                }));
            }
            GoogleSyncOp::DeleteDimension {
                sheet_id,
                dimension,
                start_index,
                count,
            } => {
                let gid = resolve_sheet_gid(&sheet_id, &temp_gids)?;
                if let Some(t) = trackers.get_mut(&gid) {
                    if dimension == "ROWS" {
                        t.row_count = t.row_count.saturating_sub(count).max(1);
                    } else {
                        t.col_count = t.col_count.saturating_sub(count).max(1);
                    }
                }
                pending_requests.push(json!({
                    "deleteDimension": {
                        "range": {
                            "sheetId": gid,
                            "dimension": dimension,
                            "startIndex": start_index,
                            "endIndex": start_index + count,
                        }
                    }
                }));
            }
            GoogleSyncOp::UpdateDimensionSize {
                sheet_id,
                dimension,
                index,
                pixel_size,
            } => {
                let gid = resolve_sheet_gid(&sheet_id, &temp_gids)?;
                let props = if pixel_size == 0 {
                    json!({ "hiddenByUser": true })
                } else {
                    json!({ "pixelSize": pixel_size, "hiddenByUser": false })
                };
                let fields = if pixel_size == 0 {
                    "hiddenByUser"
                } else {
                    "pixelSize,hiddenByUser"
                };
                pending_requests.push(json!({
                    "updateDimensionProperties": {
                        "range": {
                            "sheetId": gid,
                            "dimension": dimension,
                            "startIndex": index,
                            "endIndex": index + 1,
                        },
                        "properties": props,
                        "fields": fields,
                    }
                }));
            }
            GoogleSyncOp::MoveDimension {
                sheet_id,
                dimension,
                start_index,
                end_index,
                destination_index,
            } => {
                let gid = resolve_sheet_gid(&sheet_id, &temp_gids)?;
                pending_requests.push(json!({
                    "moveDimension": {
                        "source": {
                            "sheetId": gid,
                            "dimension": dimension,
                            "startIndex": start_index,
                            "endIndex": end_index,
                        },
                        "destinationIndex": destination_index,
                    }
                }));
            }
            GoogleSyncOp::MergeCells {
                sheet_id,
                r1,
                c1,
                r2,
                c2,
            } => {
                let gid = resolve_sheet_gid(&sheet_id, &temp_gids)?;
                pending_requests.push(json!({
                    "mergeCells": {
                        "range": {
                            "sheetId": gid,
                            "startRowIndex": r1.saturating_sub(1),
                            "endRowIndex": r2,
                            "startColumnIndex": c1.saturating_sub(1),
                            "endColumnIndex": c2,
                        },
                        "mergeType": "MERGE_ALL",
                    }
                }));
            }
            GoogleSyncOp::UnmergeCells {
                sheet_id,
                r1,
                c1,
                r2,
                c2,
            } => {
                let gid = resolve_sheet_gid(&sheet_id, &temp_gids)?;
                pending_requests.push(json!({
                    "unmergeCells": {
                        "range": {
                            "sheetId": gid,
                            "startRowIndex": r1.saturating_sub(1),
                            "endRowIndex": r2,
                            "startColumnIndex": c1.saturating_sub(1),
                            "endColumnIndex": c2,
                        }
                    }
                }));
            }
            GoogleSyncOp::FormatCatalog {
                sheet_id,
                last_row,
                merge_rows,
                black_text,
                white_background,
                clear_notes,
                extra_cols,
            } => {
                let gid = resolve_sheet_gid(&sheet_id, &temp_gids)?;
                let tracker = trackers.get(&gid).ok_or("Không tìm thấy trang tính để định dạng.")?;
                if last_row < 4 || last_row > tracker.row_count || last_row > 7142 || tracker.col_count < 7 {
                    return Err("Phạm vi định dạng mục lục không hợp lệ.".into());
                }
                let opts = GoogleCatalogFormatOptions {
                    black_text,
                    white_background,
                    clear_notes,
                    extra_cols,
                };
                append_format_catalog_requests(
                    &mut pending_requests,
                    gid,
                    last_row,
                    &opts,
                    tracker.col_count,
                    &merge_rows,
                );
            }
            GoogleSyncOp::UpdateCells { sheet_id, cells } => {
                let gid = resolve_sheet_gid(&sheet_id, &temp_gids)?;
                let max_r = cells.iter().map(|c| c.r).max().unwrap_or(1);
                let max_c = cells.iter().map(|c| c.c).max().unwrap_or(1);
                if let Some(t) = trackers.get_mut(&gid) {
                    if max_r > t.row_count {
                        let add = max_r - t.row_count;
                        pending_requests.push(json!({
                            "appendDimension": {
                                "sheetId": gid,
                                "dimension": "ROWS",
                                "length": add,
                            }
                        }));
                        t.row_count = max_r;
                    }
                    if max_c > t.col_count {
                        let add = max_c - t.col_count;
                        pending_requests.push(json!({
                            "appendDimension": {
                                "sheetId": gid,
                                "dimension": "COLUMNS",
                                "length": add,
                            }
                        }));
                        t.col_count = max_c;
                    }
                }
                for patch in &cells {
                    if let Some(req) = build_cell_patch_request(gid, patch) {
                        pending_requests.push(req);
                    }
                }
            }
        }
    }

    flush(&mut pending_requests, &mut total_applied)?;

    if let Ok(mut guard) = session.sheets.lock() {
        *guard = trackers;
    }

    Ok(GoogleSaveResult {
        spreadsheet_id: session.spreadsheet_id.clone(),
        title: session.title.clone(),
        new_gids: temp_gids,
        applied_requests: total_applied,
    })
}

fn build_full_cell_value(cell: Option<&GoogleCellView>) -> Value {
    let Some(c) = cell else {
        return json!({});
    };
    let mut obj = serde_json::Map::new();
    let raw_for_ev = if c.formula {
        &c.raw
    } else if !c.raw.is_empty() {
        &c.raw
    } else {
        &c.text
    };
    if let Some(ev) = to_extended_value(raw_for_ev, c.formula) {
        obj.insert("userEnteredValue".into(), ev);
    }

    let mut fmt = serde_json::Map::new();
    let mut tf = serde_json::Map::new();
    if let Some(ref f) = c.style.font {
        tf.insert("fontFamily".into(), json!(f));
    }
    if let Some(sz) = c.style.size {
        tf.insert("fontSize".into(), json!(sz.round() as i32));
    }
    if c.style.bold == Some(true) {
        tf.insert("bold".into(), json!(true));
    }
    if c.style.italic == Some(true) {
        tf.insert("italic".into(), json!(true));
    }
    if c.style.underline == Some(true) {
        tf.insert("underline".into(), json!(true));
    }
    if let Some(ref col) = c.style.color {
        if let Some(rgb) = hex_to_rgb_json(col) {
            tf.insert("foregroundColor".into(), rgb);
        }
    }
    if !tf.is_empty() {
        fmt.insert("textFormat".into(), Value::Object(tf));
    }
    if let Some(ref fill) = c.style.fill {
        if let Some(rgb) = hex_to_rgb_json(fill) {
            fmt.insert("backgroundColor".into(), rgb);
        }
    }
    if let Some(ref align) = c.style.align {
        let ha = match align.as_str() {
            "center" => "CENTER",
            "right" => "RIGHT",
            _ => "LEFT",
        };
        fmt.insert("horizontalAlignment".into(), json!(ha));
    }
    if let Some(ref valign) = c.style.valign {
        let va = match valign.as_str() {
            "top" => "TOP",
            "bottom" => "BOTTOM",
            _ => "MIDDLE",
        };
        fmt.insert("verticalAlignment".into(), json!(va));
    }
    if c.style.wrap == Some(true) {
        fmt.insert("wrapStrategy".into(), json!("WRAP"));
    }
    if !fmt.is_empty() {
        obj.insert("userEnteredFormat".into(), Value::Object(fmt));
    }
    if let Some(ref note_text) = c.note {
        if !note_text.is_empty() {
            obj.insert("note".into(), json!(note_text));
        }
    }
    Value::Object(obj)
}

pub fn push_sheets_to_google(
    target_url_or_id: &str,
    sheets: Vec<PushSheetPayload>,
    overwrite: bool,
    catalog_format: bool,
    recent: &RecentStore,
    auth: &GoogleAuthState,
) -> Res<GooglePushResult> {
    if sheets.is_empty() {
        return Err("Chưa có sheet nào được chọn để đẩy lên Google Sheets.".into());
    }
    for s in &sheets {
        let trimmed = s.name.trim();
        if trimmed.is_empty() || trimmed.len() > 100 {
            return Err("Tên tab đích không hợp lệ (1–100 ký tự).".into());
        }
    }

    let (spreadsheet_id, _) = parse_spreadsheet_input(target_url_or_id)?;
    let (token, email) = obtain_access_token(recent, auth)?;
    let meta = fetch_spreadsheet_meta(&spreadsheet_id, &token, &email)?;
    let batch_url = format!("{SHEETS_API_BASE}/{spreadsheet_id}:batchUpdate");

    let mut existing_by_lower: HashMap<String, GoogleSheetMeta> = meta
        .sheets
        .iter()
        .map(|s| (s.name.to_lowercase(), s.clone()))
        .collect();

    if !overwrite {
        for s in &sheets {
            let key = s.name.trim().to_lowercase();
            if existing_by_lower.contains_key(&key) {
                return Err(format!(
                    "Tab “{}” đã tồn tại trên Google Sheets “{}”. Hãy bật tùy chọn “Ghi đè nếu tab đã tồn tại” hoặc đặt tên tab khác.",
                    s.name.trim(),
                    meta.title
                ));
            }
        }
    }

    let mut pushed_tabs = Vec::with_capacity(sheets.len());
    let mut first_gid: Option<i64> = None;

    for (tab_idx, s) in sheets.into_iter().enumerate() {
        if tab_idx > 0 {
            std::thread::sleep(Duration::from_millis(300));
        }
        let tab_name = s.name.trim().to_string();
        let max_r = s.max_row.clamp(1, 100_000);
        let max_c = s.max_col.clamp(1, 512);
        let target_rows = max_r.max(20);
        let target_cols = max_c.max(8);

        let gid = if let Some(existing) = existing_by_lower.get(&tab_name.to_lowercase()).cloned() {
            let mut prep = vec![
                json!({
                    "unmergeCells": {
                        "range": { "sheetId": existing.gid }
                    }
                }),
                json!({
                    "updateSheetProperties": {
                        "properties": {
                            "sheetId": existing.gid,
                            "hidden": false,
                            "gridProperties": {
                                "rowCount": target_rows.max(existing.row_count),
                                "columnCount": target_cols.max(existing.col_count),
                            }
                        },
                        "fields": "hidden,gridProperties(rowCount,columnCount)",
                    }
                }),
                json!({
                    "updateCells": {
                        "range": { "sheetId": existing.gid },
                        "fields": "userEnteredValue,userEnteredFormat",
                    }
                }),
            ];
            if !s.color.is_empty() {
                if let Some(rgb) = hex_to_rgb_json(&s.color) {
                    prep.push(json!({
                        "updateSheetProperties": {
                            "properties": {
                                "sheetId": existing.gid,
                                "tabColorStyle": { "rgbColor": rgb }
                            },
                            "fields": "tabColorStyle",
                        }
                    }));
                }
            }
            api_post(&batch_url, &token, &email, &json!({ "requests": prep }))?;
            existing.gid
        } else {
            let mut props = serde_json::Map::new();
            props.insert("title".into(), json!(tab_name));
            props.insert(
                "gridProperties".into(),
                json!({ "rowCount": target_rows, "columnCount": target_cols }),
            );
            if !s.color.is_empty() {
                if let Some(rgb) = hex_to_rgb_json(&s.color) {
                    props.insert("tabColorStyle".into(), json!({ "rgbColor": rgb }));
                }
            }
            let resp = api_post(
                &batch_url,
                &token,
                &email,
                &json!({ "requests": [{ "addSheet": { "properties": Value::Object(props) } }] }),
            )?;
            let created_gid = resp
                .get("replies")
                .and_then(Value::as_array)
                .and_then(|r| r.first())
                .and_then(|r| r.get("addSheet"))
                .and_then(|a| a.get("properties"))
                .and_then(|p| p.get("sheetId"))
                .and_then(Value::as_i64)
                .ok_or("Google Sheets không trả về mã tab vừa tạo.")?;
            existing_by_lower.insert(
                tab_name.to_lowercase(),
                GoogleSheetMeta {
                    id: format!("gid:{created_gid}"),
                    gid: created_gid,
                    name: tab_name.clone(),
                    color: s.color.clone(),
                    visible: true,
                    row_count: target_rows,
                    col_count: target_cols,
                },
            );
            created_gid
        };

        if first_gid.is_none() {
            first_gid = Some(gid);
        }

        // Group cells by 1-based row for fast chunked grid upload.
        let mut by_row: HashMap<u32, HashMap<u32, &GoogleCellView>> = HashMap::new();
        for (addr_str, cell_view) in &s.cells {
            if let Some((r, c)) = parse_cell_addr(addr_str) {
                if r <= max_r && c <= max_c {
                    by_row.entry(r).or_default().insert(c, cell_view);
                }
            }
        }

        let chunk_size: u32 = 250;
        let mut r_start: u32 = 1;
        while r_start <= max_r {
            let r_end = (r_start + chunk_size - 1).min(max_r);
            let mut rows_json = Vec::with_capacity((r_end - r_start + 1) as usize);
            for r in r_start..=r_end {
                let row_map = by_row.get(&r);
                let mut vals = Vec::with_capacity(max_c as usize);
                for c in 1..=max_c {
                    let cell_opt = row_map.and_then(|m| m.get(&c).copied());
                    vals.push(build_full_cell_value(cell_opt));
                }
                rows_json.push(json!({ "values": vals }));
            }
            let req = json!({
                "updateCells": {
                    "range": {
                        "sheetId": gid,
                        "startRowIndex": r_start - 1,
                        "endRowIndex": r_end,
                        "startColumnIndex": 0,
                        "endColumnIndex": max_c,
                    },
                    "rows": rows_json,
                    "fields": "userEnteredValue,note,userEnteredFormat(textFormat,backgroundColor,horizontalAlignment,verticalAlignment,wrapStrategy)",
                }
            });
            api_post(&batch_url, &token, &email, &json!({ "requests": [req] }))?;
            r_start = r_end + 1;
        }

        let mut layout_reqs: Vec<Value> = Vec::new();
        for m in &s.merges {
            if m.r1 >= 1 && m.c1 >= 1 && m.r2 >= m.r1 && m.c2 >= m.c1 && (m.r2 > m.r1 || m.c2 > m.c1) {
                layout_reqs.push(json!({
                    "mergeCells": {
                        "range": {
                            "sheetId": gid,
                            "startRowIndex": m.r1 - 1,
                            "endRowIndex": m.r2,
                            "startColumnIndex": m.c1 - 1,
                            "endColumnIndex": m.c2,
                        },
                        "mergeType": "MERGE_ALL",
                    }
                }));
            }
        }

        let push_merge_rows = if catalog_format {
            let rows = safe_push_title_merge_rows(&s.cells, &s.merges, max_r);
            for &row_num in &rows {
                layout_reqs.push(json!({
                    "mergeCells": {
                        "range": {
                            "sheetId": gid,
                            "startRowIndex": row_num - 1,
                            "endRowIndex": row_num,
                            "startColumnIndex": 0,
                            "endColumnIndex": 7,
                        },
                        "mergeType": "MERGE_ALL",
                    }
                }));
            }
            rows
        } else {
            Vec::new()
        };

        if catalog_format {
            // Apply standard archival catalog formatting rules (A-G exact px, Times New Roman 15, borders row 4.., hide col H).
            let catalog_widths: [(u32, u32); 7] = [
                (1, 46),
                (2, 140),
                (3, 100),
                (4, 310),
                (5, 110),
                (6, 75),
                (7, 70),
            ];
            for (c1, px) in catalog_widths {
                layout_reqs.push(json!({
                    "updateDimensionProperties": {
                        "range": {
                            "sheetId": gid,
                            "dimension": "COLUMNS",
                            "startIndex": c1 - 1,
                            "endIndex": c1,
                        },
                        "properties": { "pixelSize": px, "hiddenByUser": false },
                        "fields": "pixelSize,hiddenByUser",
                    }
                }));
            }
            if max_c >= 8 {
                layout_reqs.push(json!({
                    "updateDimensionProperties": {
                        "range": {
                            "sheetId": gid,
                            "dimension": "COLUMNS",
                            "startIndex": 7,
                            "endIndex": 8,
                        },
                        "properties": { "hiddenByUser": true },
                        "fields": "hiddenByUser",
                    }
                }));
            }
            let table_cols = max_c.min(7);
            layout_reqs.push(json!({
                "repeatCell": {
                    "range": {
                        "sheetId": gid,
                        "startRowIndex": 0,
                        "endRowIndex": max_r,
                        "startColumnIndex": 0,
                        "endColumnIndex": max_c,
                    },
                    "cell": {
                        "userEnteredFormat": {
                            "textFormat": { "fontFamily": "Times New Roman", "fontSize": 15 },
                            "horizontalAlignment": "CENTER",
                            "verticalAlignment": "MIDDLE",
                            "wrapStrategy": "WRAP",
                        }
                    },
                    "fields": "userEnteredFormat(textFormat(fontFamily,fontSize),horizontalAlignment,verticalAlignment,wrapStrategy)",
                }
            }));
            if max_r >= 1 {
                layout_reqs.push(json!({
                    "repeatCell": {
                        "range": {
                            "sheetId": gid,
                            "startRowIndex": 0,
                            "endRowIndex": max_r.min(4),
                            "startColumnIndex": 0,
                            "endColumnIndex": table_cols,
                        },
                        "cell": {
                            "userEnteredFormat": {
                                "textFormat": { "bold": true }
                            }
                        },
                        "fields": "userEnteredFormat.textFormat.bold",
                    }
                }));
            }
            if max_r >= 4 {
                let thin = json!({
                    "style": "SOLID",
                    "width": 1,
                    "color": { "red": 0.0, "green": 0.0, "blue": 0.0 }
                });
                layout_reqs.push(json!({
                    "updateBorders": {
                        "range": {
                            "sheetId": gid,
                            "startRowIndex": 3,
                            "endRowIndex": max_r,
                            "startColumnIndex": 0,
                            "endColumnIndex": table_cols,
                        },
                        "top": thin,
                        "bottom": thin,
                        "left": thin,
                        "right": thin,
                        "innerHorizontal": thin,
                        "innerVertical": thin,
                    }
                }));
            }
        } else {
            for (&c1, &px) in &s.widths {
                if c1 >= 1 && c1 <= max_c {
                    let props = if px == 0 {
                        json!({ "hiddenByUser": true })
                    } else {
                        json!({ "pixelSize": px, "hiddenByUser": false })
                    };
                    let fields = if px == 0 { "hiddenByUser" } else { "pixelSize,hiddenByUser" };
                    layout_reqs.push(json!({
                        "updateDimensionProperties": {
                            "range": {
                                "sheetId": gid,
                                "dimension": "COLUMNS",
                                "startIndex": c1 - 1,
                                "endIndex": c1,
                            },
                            "properties": props,
                            "fields": fields,
                        }
                    }));
                }
            }
        }

        for (&r1, &px) in &s.heights {
            if catalog_format && push_merge_rows.contains(&r1) {
                continue;
            }
            if r1 >= 1 && r1 <= max_r {
                let props = if px == 0 {
                    json!({ "hiddenByUser": true })
                } else {
                    json!({ "pixelSize": px, "hiddenByUser": false })
                };
                let fields = if px == 0 { "hiddenByUser" } else { "pixelSize,hiddenByUser" };
                layout_reqs.push(json!({
                    "updateDimensionProperties": {
                        "range": {
                            "sheetId": gid,
                            "dimension": "ROWS",
                            "startIndex": r1 - 1,
                            "endIndex": r1,
                        },
                        "properties": props,
                        "fields": fields,
                    }
                }));
            }
        }
        if catalog_format && !push_merge_rows.is_empty() {
            layout_reqs.push(json!({
                "autoResizeDimensions": {
                    "dimensions": {
                        "sheetId": gid,
                        "dimension": "ROWS",
                        "startIndex": 0,
                        "endIndex": 3.min(max_r),
                    }
                }
            }));
        }

        for chunk in layout_reqs.chunks(400) {
            api_post(&batch_url, &token, &email, &json!({ "requests": chunk }))?;
        }

        pushed_tabs.push(tab_name);
    }

    let url = build_spreadsheet_url(&spreadsheet_id, first_gid);
    let _ = recent.remember_google_sheet(
        RecentGoogleSheet {
            spreadsheet_id: spreadsheet_id.clone(),
            title: meta.title.clone(),
            url: url.clone(),
            gid: first_gid,
        },
        false,
    );

    Ok(GooglePushResult {
        spreadsheet_id,
        spreadsheet_title: meta.title,
        url,
        first_gid,
        pushed_tabs,
    })
}

fn parse_comment_cell_tag(content: &str) -> (String, String, String) {
    // Recognizes an optional "[SheetName!A1] " prefix created by this app to anchor comments to a cell.
    let trimmed = content.trim_start();
    if let Some(rest) = trimmed.strip_prefix('[') {
        if let Some(close) = rest.find(']') {
            let tag = &rest[..close];
            if let Some(bang) = tag.rfind('!') {
                let sheet = tag[..bang].trim();
                let cell = tag[bang + 1..].trim().to_ascii_uppercase();
                if !sheet.is_empty() && parse_cell_addr(&cell).is_some() {
                    let body = rest[close + 1..].trim_start().to_string();
                    return (sheet.to_string(), cell, body);
                }
            }
        }
    }
    (String::new(), String::new(), content.to_string())
}

fn parse_drive_comment(val: &Value) -> GoogleCommentItem {
    let id = val.get("id").and_then(Value::as_str).unwrap_or("").to_string();
    let author = val
        .get("author")
        .and_then(|a| a.get("displayName").or_else(|| a.get("emailAddress")))
        .and_then(Value::as_str)
        .unwrap_or("Người dùng")
        .to_string();
    let raw_content = val.get("content").and_then(Value::as_str).unwrap_or("");
    let (sheet, cell, text) = parse_comment_cell_tag(raw_content);
    let time = val
        .get("modifiedTime")
        .or_else(|| val.get("createdTime"))
        .and_then(Value::as_str)
        .unwrap_or("")
        .to_string();
    let resolved = val.get("resolved").and_then(Value::as_bool).unwrap_or(false);
    let quoted = val
        .get("quotedFileContent")
        .and_then(|q| q.get("value"))
        .and_then(Value::as_str)
        .unwrap_or("")
        .to_string();
    let replies = val
        .get("replies")
        .and_then(Value::as_array)
        .map(|arr| {
            arr.iter()
                .filter(|r| r.get("deleted").and_then(Value::as_bool) != Some(true))
                .map(|r| GoogleCommentReply {
                    id: r.get("id").and_then(Value::as_str).unwrap_or("").to_string(),
                    author: r
                        .get("author")
                        .and_then(|a| a.get("displayName").or_else(|| a.get("emailAddress")))
                        .and_then(Value::as_str)
                        .unwrap_or("Người dùng")
                        .to_string(),
                    text: r.get("content").and_then(Value::as_str).unwrap_or("").to_string(),
                    time: r
                        .get("modifiedTime")
                        .or_else(|| r.get("createdTime"))
                        .and_then(Value::as_str)
                        .unwrap_or("")
                        .to_string(),
                    action: r.get("action").and_then(Value::as_str).unwrap_or("").to_string(),
                })
                .collect()
        })
        .unwrap_or_default();
    GoogleCommentItem {
        id,
        author,
        text,
        time,
        resolved,
        sheet,
        cell,
        quoted,
        replies,
    }
}

fn session_spreadsheet_id(session_id: &str, registry: &GoogleRegistry) -> Res<String> {
    let guard = registry
        .0
        .lock()
        .map_err(|_| "Phiên Google Sheets bị gián đoạn.".to_string())?;
    guard
        .get(session_id)
        .map(|s| s.spreadsheet_id.clone())
        .ok_or_else(|| "Phiên Google Sheets đã đóng hoặc không hợp lệ.".to_string())
}

fn parse_sheet_comments(resp: &Value) -> Vec<GoogleCommentItem> {
    let mut anchors = HashMap::new();
    if let Some(sheets)=resp.get("sheets").and_then(Value::as_array) {
        for sheet in sheets {
            let name=sheet.pointer("/properties/title").and_then(Value::as_str).unwrap_or("");
            for anchor in sheet.get("commentAnchors").and_then(Value::as_array).into_iter().flatten() {
                if let Some(id)=anchor.get("anchorId").and_then(Value::as_str) {
                    let r=anchor.pointer("/range/startRowIndex").and_then(Value::as_u64).unwrap_or(0)+1;
                    let c=anchor.pointer("/range/startColumnIndex").and_then(Value::as_u64).unwrap_or(0)+1;
                    if r<=100_000 && c<=512 { anchors.insert(id.to_string(),(name.to_string(),cell_addr(r as u32,c as u32))); }
                }
            }
        }
    }
    resp.get("comments").and_then(Value::as_array).into_iter().flatten().filter_map(|thread| {
        let id=thread.get("commentId").and_then(Value::as_str)?;
        let head=thread.get("headPost").unwrap_or(&Value::Null);
        if head.get("deleted").and_then(Value::as_bool)==Some(true) {return None;}
        let anchored=thread.get("anchorId").and_then(Value::as_str).and_then(|a|anchors.get(a)).cloned();
        let raw=head.get("content").and_then(Value::as_str).unwrap_or("");
        let (legacy_sheet,legacy_cell,legacy_text)=parse_comment_cell_tag(raw);
        let is_legacy=anchored.is_none()&&!legacy_sheet.is_empty()&&!legacy_cell.is_empty();
        let (sheet,cell)=anchored.unwrap_or((legacy_sheet,legacy_cell));
        let replies=thread.get("replies").and_then(Value::as_array).into_iter().flatten().filter(|p|p.get("deleted").and_then(Value::as_bool)!=Some(true)).map(|p|GoogleCommentReply{
            id:p.get("postId").and_then(Value::as_str).unwrap_or("").to_string(),
            author:p.pointer("/author/displayName").and_then(Value::as_str).unwrap_or("Người dùng").to_string(),
            text:p.get("content").and_then(Value::as_str).unwrap_or("").to_string(),
            time:p.get("updateTime").or_else(||p.get("createTime")).and_then(Value::as_str).unwrap_or("").to_string(),
            action:p.get("commentAction").and_then(Value::as_str).unwrap_or("").to_ascii_lowercase(),
        }).collect();
        Some(GoogleCommentItem{id:if is_legacy{id.to_string()}else{format!("sheets:{id}")},author:head.pointer("/author/displayName").and_then(Value::as_str).unwrap_or("Người dùng").to_string(),
            text:if is_legacy{legacy_text}else{raw.to_string()},
            time:head.get("updateTime").or_else(||head.get("createTime")).and_then(Value::as_str).unwrap_or("").to_string(),
            resolved:thread.get("status").and_then(Value::as_str)==Some("RESOLVED"),sheet,cell,quoted:String::new(),replies})
    }).collect()
}

fn sheet_comment_update(url: &str, token: &str, email: &str, request: Value) -> Res<Value> {
    let result=api_post(url,token,email,&json!({"requests":[request]}))?;
    if result.get("commentUpdateState").and_then(Value::as_str)==Some("ALL_FAILED_UNKNOWN_REASON") {
        return Err("Google chưa xác nhận lưu nhận xét. Hãy tải lại để kiểm tra trước khi thử lại.".into());
    }
    Ok(result)
}

pub fn list_comments(
    session_id: &str,
    recent: &RecentStore,
    auth: &GoogleAuthState,
    registry: &GoogleRegistry,
) -> Res<Vec<GoogleCommentItem>> {
    let spreadsheet_id = session_spreadsheet_id(session_id, registry)?;
    let (token, email) = obtain_access_token(recent, auth)?;
    let fields=encode_uri_component("spreadsheetId,comments,sheets(properties(sheetId,title),commentAnchors)");
    let url=format!("{SHEETS_API_BASE}/{spreadsheet_id}?commentsViewMode=COMMENTS_VIEW_MODE_INCLUDED&fields={fields}");
    let resp=api_get(&url,&token,&email).map_err(format_drive_comment_error)?;
    let mut items=parse_sheet_comments(&resp);
    let fields=encode_uri_component("nextPageToken,comments(id,content,deleted,author(displayName,emailAddress),createdTime,modifiedTime,resolved,quotedFileContent,replies(id,content,deleted,author(displayName,emailAddress),createdTime,modifiedTime,action))");
    let mut token_page=String::new();let mut seen=std::collections::HashSet::new();
    let native_ids:std::collections::HashSet<String>=items.iter().map(|c|c.id.strip_prefix("sheets:").unwrap_or(&c.id).to_string()).collect();
    loop {
        let url=format!("{DRIVE_API_BASE}/{spreadsheet_id}/comments?includeDeleted=false&pageSize=100&fields={fields}{}",if token_page.is_empty(){String::new()}else{format!("&pageToken={}",encode_uri_component(&token_page))});
        let page=api_get(&url,&token,&email).map_err(format_drive_comment_error)?;
        for c in page.get("comments").and_then(Value::as_array).into_iter().flatten() {
            if c.get("deleted").and_then(Value::as_bool)!=Some(true) {
                let parsed=parse_drive_comment(c);
                if !native_ids.contains(&parsed.id) && !parsed.sheet.is_empty() && !parsed.cell.is_empty() { items.push(parsed); }
            }
        }
        let next=page.get("nextPageToken").and_then(Value::as_str).unwrap_or("");
        if next.is_empty(){break;}
        if !seen.insert(next.to_string()){return Err("Không thể tải hết nhận xét do phân trang bị lặp.".into());}
        token_page=next.to_string();
    }
    Ok(items)
}

pub fn add_comment(
    session_id: &str,
    content: &str,
    sheet_name: &str,
    cell_addr_str: &str,
    _quoted_text: &str,
    recent: &RecentStore,
    auth: &GoogleAuthState,
    registry: &GoogleRegistry,
) -> Res<GoogleCommentItem> {
    let body_text = content.trim();
    if body_text.is_empty() {
        return Err("Hãy nhập nội dung nhận xét.".into());
    }
    let spreadsheet_id = session_spreadsheet_id(session_id, registry)?;
    let (token, email) = obtain_access_token(recent, auth)?;
    let (row,col)=parse_cell_addr(cell_addr_str.trim()).ok_or("Địa chỉ ô nhận xét không hợp lệ.")?;
    let session={let guard=registry.0.lock().map_err(|_|"Phiên sheet bị gián đoạn.")?;guard.get(session_id).cloned().ok_or("Phiên Google Sheets đã đóng.")?};
    let gid={let sheets=session.sheets.lock().map_err(|_|"Phiên sheet bị gián đoạn.")?;
        sheets.iter().find(|(_,s)|s.title==sheet_name.trim()).map(|(id,_)|*id).ok_or("Không tìm thấy tab để thêm nhận xét.")?};
    let url=format!("{SHEETS_API_BASE}/{spreadsheet_id}:batchUpdate");
    let result=sheet_comment_update(&url,&token,&email,json!({"insertComment":{"content":body_text,"coordinate":{"sheetId":gid,"rowIndex":row-1,"columnIndex":col-1}}}))?;
    let mut thread=result.pointer("/replies/0/insertComment/commentThread").cloned().ok_or("Google chưa trả về nhận xét mới; hãy tải lại trước khi thử lại.")?;
    let anchor=thread.get("anchorId").and_then(Value::as_str).unwrap_or("new-comment-anchor").to_string();
    if let Some(object)=thread.as_object_mut(){object.insert("anchorId".into(),json!(anchor));}
    let fake=json!({"comments":[thread],"sheets":[{"properties":{"title":sheet_name},"commentAnchors":[{"anchorId":anchor,"range":{"startRowIndex":row-1,"startColumnIndex":col-1}}]}]});
    parse_sheet_comments(&fake).into_iter().next().ok_or_else(||"Google chưa trả về mã nhận xét mới.".into())
}

pub fn reply_comment(
    session_id: &str,
    comment_id: &str,
    content: &str,
    action: &str,
    recent: &RecentStore,
    auth: &GoogleAuthState,
    registry: &GoogleRegistry,
) -> Res<GoogleCommentReply> {
    let cid = comment_id.trim();
    if cid.is_empty() {
        return Err("Thiếu mã nhận xét.".into());
    }
    let act = action.trim();
    let body_text = content.trim();
    if body_text.is_empty() && act != "resolve" && act != "reopen" {
        return Err("Hãy nhập nội dung trả lời.".into());
    }
    let spreadsheet_id = session_spreadsheet_id(session_id, registry)?;
    let (token, email) = obtain_access_token(recent, auth)?;
    if let Some(native_id)=cid.strip_prefix("sheets:") {
        let mut post=serde_json::Map::new();
        if !body_text.is_empty(){post.insert("content".into(),json!(body_text));}
        if act=="resolve"||act=="reopen"{post.insert("commentAction".into(),json!(act.to_ascii_uppercase()));}
        let result=sheet_comment_update(&format!("{SHEETS_API_BASE}/{spreadsheet_id}:batchUpdate"),&token,&email,json!({"addCommentReply":{"commentId":native_id,"post":post}}))?;
        let p=result.pointer("/replies/0/addCommentReply/post").unwrap_or(&Value::Null);
        return Ok(GoogleCommentReply{id:p.get("postId").and_then(Value::as_str).unwrap_or("").to_string(),author:p.pointer("/author/displayName").and_then(Value::as_str).unwrap_or("Người dùng").to_string(),text:body_text.to_string(),time:p.get("createTime").and_then(Value::as_str).unwrap_or("").to_string(),action:act.to_string()});
    }
    let mut payload = serde_json::Map::new();
    if !body_text.is_empty() {
        payload.insert("content".into(), json!(body_text));
    }
    if act == "resolve" || act == "reopen" {
        payload.insert("action".into(), json!(act));
    }
    let fields = encode_uri_component(
        "id,content,author(displayName,emailAddress),createdTime,modifiedTime,action",
    );
    let url = format!(
        "{DRIVE_API_BASE}/{spreadsheet_id}/comments/{}/replies?fields={fields}",
        encode_uri_component(cid)
    );
    let resp = api_post(&url, &token, &email, &Value::Object(payload))
        .map_err(format_drive_comment_error)?;
    Ok(GoogleCommentReply {
        id: resp.get("id").and_then(Value::as_str).unwrap_or("").to_string(),
        author: resp
            .get("author")
            .and_then(|a| a.get("displayName").or_else(|| a.get("emailAddress")))
            .and_then(Value::as_str)
            .unwrap_or("Người dùng")
            .to_string(),
        text: resp.get("content").and_then(Value::as_str).unwrap_or("").to_string(),
        time: resp
            .get("modifiedTime")
            .or_else(|| resp.get("createdTime"))
            .and_then(Value::as_str)
            .unwrap_or("")
            .to_string(),
        action: resp.get("action").and_then(Value::as_str).unwrap_or(act).to_string(),
    })
}

pub fn delete_comment(
    session_id: &str,
    comment_id: &str,
    recent: &RecentStore,
    auth: &GoogleAuthState,
    registry: &GoogleRegistry,
) -> Res<()> {
    let cid = comment_id.trim();
    if cid.is_empty() {
        return Err("Thiếu mã nhận xét cần xóa.".into());
    }
    let spreadsheet_id = session_spreadsheet_id(session_id, registry)?;
    let (token, email) = obtain_access_token(recent, auth)?;
    if let Some(native_id)=cid.strip_prefix("sheets:") {
        sheet_comment_update(&format!("{SHEETS_API_BASE}/{spreadsheet_id}:batchUpdate"),&token,&email,json!({"deleteComment":{"commentId":native_id}}))?;
        return Ok(());
    }
    let url = format!(
        "{DRIVE_API_BASE}/{spreadsheet_id}/comments/{}",
        encode_uri_component(cid)
    );
    api_delete(&url, &token, &email).map_err(format_drive_comment_error)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn export_sheet_pdf_read_only_returns_pdf_and_validates_session() {
        use rsa::pkcs8::{EncodePrivateKey, LineEnding};
        use std::io::{BufRead, BufReader, Read, Write};
        use std::net::{TcpListener, TcpStream};
        use std::sync::{
            atomic::{AtomicBool, Ordering},
            Arc,
        };

        let mut rng = rsa::rand_core::OsRng;
        let priv_key = RsaPrivateKey::new(&mut rng, 1024).expect("generate test RSA key");
        let pem = priv_key
            .to_pkcs8_pem(LineEnding::LF)
            .expect("encode PKCS8 PEM")
            .to_string();

        let listener = TcpListener::bind("127.0.0.1:0").expect("bind local mock HTTP");
        let addr = listener.local_addr().unwrap();
        let stop = Arc::new(AtomicBool::new(false));
        let stop_srv = Arc::clone(&stop);
        let expected_aud = format!("http://{addr}/oauth2/token");
        let expected_aud_srv = expected_aud.clone();

        let server = std::thread::spawn(move || {
            for stream in listener.incoming() {
                if stop_srv.load(Ordering::SeqCst) {
                    break;
                }
                let Ok(mut sock) = stream else { break };
                let mut reader = BufReader::new(sock.try_clone().unwrap());
                let mut request_line = String::new();
                if reader.read_line(&mut request_line).unwrap_or(0) == 0 {
                    continue;
                }
                let parts: Vec<&str> = request_line.split_whitespace().collect();
                if parts.len() < 2 {
                    continue;
                }
                let target = parts[1].to_string();
                let mut content_len: usize = 0;
                let mut auth_header = String::new();
                loop {
                    let mut line = String::new();
                    if reader.read_line(&mut line).unwrap_or(0) == 0 {
                        break;
                    }
                    let trimmed = line.trim();
                    if trimmed.is_empty() {
                        break;
                    }
                    if let Some((name, val)) = trimmed.split_once(':') {
                        if name.eq_ignore_ascii_case("Content-Length") {
                            content_len = val.trim().parse().unwrap_or(0);
                        } else if name.eq_ignore_ascii_case("Authorization") {
                            auth_header = val.trim().to_string();
                        }
                    }
                }
                let mut body = vec![0u8; content_len];
                if content_len > 0 {
                    let _ = reader.read_exact(&mut body);
                }

                let (content_type, body_bytes) = if target == "/oauth2/token" {
                    let body_str = String::from_utf8_lossy(&body);
                    let assertion = body_str
                        .split('&')
                        .find_map(|kv| kv.strip_prefix("assertion="))
                        .map(decode_uri_component)
                        .expect("OAuth request missing assertion JWT");
                    let segs: Vec<&str> = assertion.split('.').collect();
                    let claims: Value = serde_json::from_slice(
                        &URL_SAFE_NO_PAD.decode(segs[1]).unwrap(),
                    )
                    .unwrap();
                    assert_eq!(claims["aud"], expected_aud_srv);
                    (
                        "application/json",
                        serde_json::to_vec(&json!({
                            "access_token": "mock-pdf-tok",
                            "expires_in": 3600,
                            "token_type": "Bearer"
                        }))
                        .unwrap(),
                    )
                } else if target.starts_with("/v4/spreadsheets/1PdfExportTestId_0123456") {
                    assert_eq!(auth_header, "Bearer mock-pdf-tok");
                    (
                        "application/json",
                        serde_json::to_vec(&json!({
                            "spreadsheetId": "1PdfExportTestId_0123456",
                            "properties": { "title": "Export PDF Test" },
                            "sheets": [
                                { "properties": { "sheetId": 21, "title": "1-1", "index": 0, "sheetType": "GRID", "gridProperties": { "rowCount": 20, "columnCount": 8 } } }
                            ]
                        }))
                        .unwrap(),
                    )
                } else if target.starts_with("/d/1PdfExportTestId_0123456/export?") {
                    assert_eq!(auth_header, "Bearer mock-pdf-tok");
                    assert!(target.contains("format=pdf"));
                    assert!(target.contains("size=A4"));
                    assert!(target.contains("fitw=true"));
                    assert!(target.contains("gid=21"));
                    ("application/pdf", b"%PDF-1.4\n1 0 obj\n<<>>\nendobj\n%%EOF\n".to_vec())
                } else {
                    ("text/plain", b"NOT_A_PDF".to_vec())
                };

                let resp_head = format!(
                    "HTTP/1.1 200 OK\r\nContent-Type: {content_type}\r\nContent-Length: {}\r\nConnection: close\r\n\r\n",
                    body_bytes.len()
                );
                let _ = sock.write_all(resp_head.as_bytes());
                let _ = sock.write_all(&body_bytes);
                let _ = sock.flush();
            }
        });

        let dir = tempfile::tempdir().unwrap();
        let sa_path = dir.path().join("service-account.json");
        fs::write(
            &sa_path,
            serde_json::to_vec(&json!({
                "type": "service_account",
                "project_id": "test-project",
                "client_email": "test-bot@example.iam.gserviceaccount.com",
                "private_key": pem,
                "token_uri": expected_aud,
            }))
            .unwrap(),
        )
        .unwrap();

        let store = RecentStore::new(dir.path().join("recent.json"));
        let auth = GoogleAuthState::default();
        let registry = GoogleRegistry::default();
        set_service_account_file(&sa_path, &store, &auth).unwrap();

        let api_base = format!("http://{addr}/v4/spreadsheets");
        let docs_base = format!("http://{addr}/d");
        let info = open_spreadsheet_with_base(
            "1PdfExportTestId_0123456",
            None,
            false,
            &store,
            &auth,
            &registry,
            &api_base,
        )
        .expect("Google metadata should load");

        let gid = info.active_gid.expect("visible sheet");
        let pdf = export_sheet_pdf_with_base(&info.session_id, gid, &store, &auth, &registry, &docs_base)
            .expect("PDF export should succeed");
        assert!(pdf.starts_with(b"%PDF"));
        assert!(export_sheet_pdf_with_base(&info.session_id, 999, &store, &auth, &registry, &docs_base).is_err());

        close_session(&info.session_id, &registry);
        assert!(export_sheet_pdf_with_base(&info.session_id, gid, &store, &auth, &registry, &docs_base).is_err());

        stop.store(true, Ordering::SeqCst);
        let _ = TcpStream::connect(addr);
        server.join().unwrap();
    }

    #[test]
    fn only_completed_session_becomes_active() {
        let dir = tempfile::tempdir().unwrap();
        let store = RecentStore::new(dir.path().join("recent.json"));
        let previous = RecentGoogleSheet { spreadsheet_id: "previous".into(), title: "Old".into(), url: "old".into(), gid: Some(1) };
        store.remember_google_sheet(previous.clone(), true).unwrap();
        let attempted = RecentGoogleSheet { spreadsheet_id: "next".into(), title: "Next".into(), url: "next".into(), gid: Some(7) };
        store.remember_google_sheet(attempted, false).unwrap();
        assert_eq!(store.read().unwrap().google_sheet, Some(previous));

        let registry = GoogleRegistry::default();
        let mut sheets = HashMap::new();
        sheets.insert(7, SheetTracker { title: "Tab".into(), row_count: 5, col_count: 7 });
        registry.0.lock().unwrap().insert("session".into(), std::sync::Arc::new(GoogleSession { spreadsheet_id: "next".into(), title: "Next".into(), sheets: Mutex::new(sheets) }));
        assert!(remember_active_session("session", Some(8), &store, &registry).is_err());
        assert_eq!(store.read().unwrap().google_sheet.unwrap().spreadsheet_id, "previous");
        remember_active_session("session", Some(7), &store, &registry).unwrap();
        let saved=store.read().unwrap().google_sheet.unwrap();
        assert_eq!(saved.spreadsheet_id, "next");
        assert_eq!(saved.gid, Some(7));
    }

    #[test]
    fn maps_native_sheet_comments_and_preserves_legacy_tagged_threads() {
        let data=json!({"sheets":[{"properties":{"sheetId":12,"title":"2-24"},"commentAnchors":[{"anchorId":"a","range":{"sheetId":12,"startRowIndex":4,"startColumnIndex":2}}]}],
            "comments":[{"commentId":"native","anchorId":"a","status":"OPEN","headPost":{"content":"Check date","author":{"displayName":"Reviewer"}},"replies":[{"postId":"p","content":"Done","commentAction":"RESOLVE"}]},
            {"commentId":"old","status":"OPEN","headPost":{"content":"[2-25!D7] Old comment"}},
            {"commentId":"closed","status":"RESOLVED","headPost":{"content":"Other"}}]});
        let items=parse_sheet_comments(&data);assert_eq!(items.len(),3);
        assert_eq!((&items[0].id,&items[0].sheet,&items[0].cell),(&"sheets:native".to_string(),&"2-24".to_string(),&"C5".to_string()));
        assert_eq!(items[0].replies[0].action,"resolve");
        assert_eq!((&items[1].id,&items[1].sheet,&items[1].cell,&items[1].text),(&"old".to_string(),&"2-25".to_string(),&"D7".to_string(),&"Old comment".to_string()));
        assert!(items[2].resolved);
    }

    #[test]
    fn retains_google_borders_on_empty_cells_and_ignores_empty_borders() {
        let cell = parse_cell_from_google(&json!({"effectiveFormat":{"borders":{"top":{"style":"SOLID","color":{"red":0,"green":0,"blue":0}}}}})).unwrap();
        assert_eq!(cell.style.borders.as_ref().unwrap()["top"]["style"], "SOLID");
        assert!(parse_cell_from_google(&json!({"effectiveFormat":{"borders":{"top":{"style":"NONE"}}}})).is_none());
    }

    #[test]
    fn parses_standard_and_user_scoped_google_sheets_urls_with_gid() {
        let (id, gid) = parse_spreadsheet_input(
            "https://docs.google.com/spreadsheets/d/1TestSpreadsheetIdExample_0123456789abcdef/edit?gid=1089409712#gid=1089409712",
        )
        .unwrap();
        assert_eq!(id, "1TestSpreadsheetIdExample_0123456789abcdef");
        assert_eq!(gid, Some(1089409712));

        let (id2, gid2) = parse_spreadsheet_input(
            "  https://docs.google.com/spreadsheets/u/1/d/1AbCdEfGhIjKlMnOpQrStUvWxYz_0123456789/edit#gid=0 ",
        )
        .unwrap();
        assert_eq!(id2, "1AbCdEfGhIjKlMnOpQrStUvWxYz_0123456789");
        assert_eq!(gid2, Some(0));

        let (id3, gid3) =
            parse_spreadsheet_input("1TestSpreadsheetIdExample_0123456789abcdef").unwrap();
        assert_eq!(id3, "1TestSpreadsheetIdExample_0123456789abcdef");
        assert_eq!(gid3, None);

        assert!(parse_spreadsheet_input("https://example.com/not-a-sheet").is_err());
        assert!(parse_spreadsheet_input("short").is_err());
    }

    #[test]
    fn quotes_hyphenated_and_apostrophe_sheet_titles_safely() {
        assert_eq!(quote_a1_sheet("1-1"), "'1-1'");
        assert_eq!(quote_a1_sheet("O'Brien"), "'O''Brien'");
    }

    #[test]
    fn extended_value_preserves_leading_zeros_folios_dates_and_formulas() {
        assert_eq!(
            to_extended_value("=SUM(A5:A10)", true),
            Some(json!({ "formulaValue": "=SUM(A5:A10)" }))
        );
        assert_eq!(
            to_extended_value("1-2", false),
            Some(json!({ "stringValue": "1-2" }))
        );
        assert_eq!(
            to_extended_value("0007", false),
            Some(json!({ "stringValue": "0007" }))
        );
        assert_eq!(
            to_extended_value("'0007", false),
            Some(json!({ "stringValue": "0007" }))
        );
        assert_eq!(
            to_extended_value("12/05/2023", false),
            Some(json!({ "stringValue": "12/05/2023" }))
        );
        assert_eq!(
            to_extended_value("1E5", false),
            Some(json!({ "stringValue": "1E5" }))
        );
        assert_eq!(
            to_extended_value("25", false),
            Some(json!({ "numberValue": 25.0 }))
        );
        assert_eq!(to_extended_value("", false), None);
    }

    #[test]
    fn http_agent_initializes_native_tls_backend() {
        assert!(http_agent().is_ok());
    }

    #[test]
    fn open_and_read_sheet_via_http() {
        use rsa::pkcs8::{EncodePrivateKey, LineEnding};
        use std::io::{BufRead, BufReader, Read, Write};
        use std::net::{TcpListener, TcpStream};
        use std::sync::{
            atomic::{AtomicBool, Ordering},
            Arc, Mutex,
        };

        // Generate an ephemeral 1024-bit RSA key for RS256 Service Account JWT signing in-memory.
        let mut rng = rsa::rand_core::OsRng;
        let priv_key = RsaPrivateKey::new(&mut rng, 1024).expect("generate test RSA key");
        let pem = priv_key
            .to_pkcs8_pem(LineEnding::LF)
            .expect("encode PKCS8 PEM")
            .to_string();

        let listener = TcpListener::bind("127.0.0.1:0").expect("bind local mock HTTP");
        let addr = listener.local_addr().unwrap();
        let stop = Arc::new(AtomicBool::new(false));
        let stop_srv = Arc::clone(&stop);
        let requests = Arc::new(Mutex::new(Vec::<(String, String, Option<String>)>::new()));
        let reqs_srv = Arc::clone(&requests);
        let expected_aud = format!("http://{addr}/oauth2/token");
        let expected_aud_srv = expected_aud.clone();

        let server = std::thread::spawn(move || {
            for stream in listener.incoming() {
                if stop_srv.load(Ordering::SeqCst) {
                    break;
                }
                let Ok(mut sock) = stream else { break };
                let mut reader = BufReader::new(sock.try_clone().unwrap());
                let mut request_line = String::new();
                if reader.read_line(&mut request_line).unwrap_or(0) == 0 {
                    continue;
                }
                let parts: Vec<&str> = request_line.split_whitespace().collect();
                if parts.len() < 2 {
                    continue;
                }
                let method = parts[0].to_string();
                let target = parts[1].to_string();
                let mut content_len: usize = 0;
                let mut auth_header: Option<String> = None;
                loop {
                    let mut line = String::new();
                    if reader.read_line(&mut line).unwrap_or(0) == 0 {
                        break;
                    }
                    let trimmed = line.trim();
                    if trimmed.is_empty() {
                        break;
                    }
                    if let Some((name, val)) = trimmed.split_once(':') {
                        if name.eq_ignore_ascii_case("Content-Length") {
                            content_len = val.trim().parse().unwrap_or(0);
                        } else if name.eq_ignore_ascii_case("Authorization") {
                            auth_header = Some(val.trim().to_string());
                        }
                    }
                }
                let mut body = vec![0u8; content_len];
                if content_len > 0 {
                    let _ = reader.read_exact(&mut body);
                }
                let body_str = String::from_utf8_lossy(&body).into_owned();
                reqs_srv
                    .lock()
                    .unwrap()
                    .push((method.clone(), target.clone(), auth_header.clone()));

                let json_body = if target == "/oauth2/token" {
                    assert_eq!(method, "POST");
                    let assertion = body_str
                        .split('&')
                        .find_map(|kv| kv.strip_prefix("assertion="))
                        .map(decode_uri_component)
                        .expect("OAuth request missing assertion JWT");
                    let segs: Vec<&str> = assertion.split('.').collect();
                    assert_eq!(segs.len(), 3, "JWT must have 3 dot-separated parts");
                    let claims: Value = serde_json::from_slice(
                        &URL_SAFE_NO_PAD
                            .decode(segs[1])
                            .expect("decode JWT claims"),
                    )
                    .expect("parse JWT claims JSON");
                    assert_eq!(
                        claims.get("iss").and_then(Value::as_str),
                        Some("test-bot@example.iam.gserviceaccount.com")
                    );
                    assert_eq!(
                        claims.get("aud").and_then(Value::as_str),
                        Some(expected_aud_srv.as_str())
                    );
                    json!({
                        "access_token": "mock-access-token",
                        "expires_in": 3600,
                        "token_type": "Bearer"
                    })
                } else if target.contains("includeGridData=false") {
                    assert_eq!(auth_header.as_deref(), Some("Bearer mock-access-token"));
                    json!({
                        "spreadsheetId": "1MockSheetId_0123456789",
                        "properties": {
                            "title": "Ho so R5.5",
                            "spreadsheetTheme": {
                                "themeColors": [
                                    { "colorType": "TEXT", "color": { "rgbColor": {} } }
                                ]
                            }
                        },
                        "sheets": [
                            {
                                "properties": {
                                    "sheetId": 101,
                                    "title": "1-1",
                                    "index": 0,
                                    "sheetType": "GRID",
                                    "tabColorStyle": { "themeColor": "TEXT" },
                                    "gridProperties": { "rowCount": 50, "columnCount": 12 }
                                }
                            },
                            {
                                "properties": {
                                    "sheetId": 202,
                                    "title": "2-1",
                                    "index": 1,
                                    "sheetType": "GRID",
                                    "gridProperties": { "rowCount": 40, "columnCount": 10 }
                                }
                            }
                        ]
                    })
                } else {
                    assert!(target.contains("includeGridData=true"));
                    assert!(target.contains("borders"));
                    assert_eq!(auth_header.as_deref(), Some("Bearer mock-access-token"));
                    json!({
                        "properties": {
                            "spreadsheetTheme": {
                                "themeColors": [
                                    { "colorType": "TEXT", "color": { "rgbColor": {} } }
                                ]
                            }
                        },
                        "sheets": [
                            {
                                "properties": {
                                    "sheetId": 101,
                                    "title": "1-1",
                                    "tabColorStyle": { "rgbColor": {} },
                                    "gridProperties": { "rowCount": 50, "columnCount": 12 }
                                },
                                "merges": [
                                    {
                                        "startRowIndex": 0,
                                        "endRowIndex": 1,
                                        "startColumnIndex": 0,
                                        "endColumnIndex": 2
                                    }
                                ],
                                "data": [
                                    {
                                        "startRow": 0,
                                        "startColumn": 0,
                                        "columnMetadata": [
                                            { "pixelSize": 95 }
                                        ],
                                        "rowMetadata": [
                                            { "pixelSize": 28 }
                                        ],
                                        "rowData": [
                                            {
                                                "values": [
                                                    { "formattedValue": "MUC LUC" }
                                                ]
                                            },
                                            {
                                                "values": [
                                                    {
                                                        "formattedValue": "0007",
                                                        "userEnteredValue": { "stringValue": "0007" },
                                                        "note": "Kiem tra to 0007"
                                                    },
                                                    {
                                                        "formattedValue": "10",
                                                        "userEnteredValue": { "formulaValue": "=5+5" }
                                                    }
                                                ]
                                            }
                                        ]
                                    }
                                ]
                            }
                        ]
                    })
                };

                let body_bytes = serde_json::to_vec(&json_body).unwrap();
                let resp_head = format!(
                    "HTTP/1.1 200 OK\r\nContent-Type: application/json\r\nContent-Length: {}\r\nConnection: close\r\n\r\n",
                    body_bytes.len()
                );
                let _ = sock.write_all(resp_head.as_bytes());
                let _ = sock.write_all(&body_bytes);
                let _ = sock.flush();
            }
        });

        let dir = tempfile::tempdir().unwrap();
        let sa_path = dir.path().join("service-account.json");
        fs::write(
            &sa_path,
            serde_json::to_vec(&json!({
                "type": "service_account",
                "project_id": "test-project",
                "client_email": "test-bot@example.iam.gserviceaccount.com",
                "private_key": pem,
                "token_uri": expected_aud,
            }))
            .unwrap(),
        )
        .unwrap();

        let store = RecentStore::new(dir.path().join("recent.json"));
        let auth = GoogleAuthState::default();
        let reg = GoogleRegistry::default();
        let status = set_service_account_file(&sa_path, &store, &auth).unwrap();
        assert!(status.configured);
        assert_eq!(status.source, "saved");

        let api_base = format!("http://{addr}/v4/spreadsheets");
        let wb = open_spreadsheet_with_base(
            "https://docs.google.com/spreadsheets/d/1MockSheetId_0123456789/edit#gid=101",
            None,
            true,
            &store,
            &auth,
            &reg,
            &api_base,
        )
        .expect("open_spreadsheet_with_base should succeed");
        assert_eq!(wb.title, "Ho so R5.5");
        assert_eq!(wb.active_gid, Some(101));
        assert_eq!(wb.sheets.len(), 2);
        assert_eq!(wb.sheets[0].color, "#000000");

        let grid = read_sheet_grid_with_base(&wb.session_id, 101, &store, &auth, &reg, &api_base)
            .expect("read_sheet_grid_with_base should succeed");
        assert_eq!(grid.name, "1-1");
        assert_eq!(grid.merges.len(), 1);
        assert_eq!(grid.widths.get(&1), Some(&95));
        assert_eq!(grid.heights.get(&1), Some(&28));
        assert_eq!(grid.cells.get("A2").map(|c| c.text.as_str()), Some("0007"));
        assert_eq!(
            grid.cells.get("A2").and_then(|c| c.note.as_deref()),
            Some("Kiem tra to 0007")
        );
        assert!(grid.cells.get("B2").is_some_and(|c| c.formula && c.raw == "=5+5"));

        stop.store(true, Ordering::SeqCst);
        let _ = TcpStream::connect(addr);
        server.join().unwrap();

        let recorded = requests.lock().unwrap();
        let token_hits = recorded.iter().filter(|(_, p, _)| p == "/oauth2/token").count();
        assert_eq!(token_hits, 1, "OAuth token should be cached across calls");
        assert_eq!(recorded.len(), 3);

        // Optional live HTTPS verification when TEST_GOOGLE_SHEET_URL is explicitly supplied.
        if let Ok(test_url) = env::var("TEST_GOOGLE_SHEET_URL") {
            let trimmed = test_url.trim();
            if !trimmed.is_empty() {
                let live_dir = tempfile::tempdir().unwrap();
                let live_store = RecentStore::new(live_dir.path().join("recent.json"));
                let live_auth = GoogleAuthState::default();
                let live_reg = GoogleRegistry::default();
                let live_status = auth_status(&live_store);
                assert!(live_status.configured, "Service Account should be auto-discovered");
                let live_wb =
                    open_spreadsheet(trimmed, None, false, &live_store, &live_auth, &live_reg)
                        .expect("open_spreadsheet should succeed over HTTPS");
                assert!(!live_wb.sheets.is_empty());
                let live_gid = live_wb.active_gid.expect("active gid should be resolved");
                let live_grid =
                    read_sheet_grid(&live_wb.session_id, live_gid, &live_store, &live_auth, &live_reg)
                        .expect("read_sheet_grid should succeed over HTTPS");
                assert!(live_grid.max_row >= 1 && live_grid.max_col >= 1);
                assert!(!live_grid.cells.is_empty());
            }
        }
    }

    #[test]
    fn extracts_black_and_theme_tab_colors_and_clears_absent_ones() {
        let theme_colors = HashMap::from([("TEXT".to_string(), "#000000".to_string())]);
        // Proto3 omits zero rgb fields -> black tab is {"rgbColor": {}}
        let black_rgb = json!({ "tabColorStyle": { "rgbColor": {} }, "tabColor": {} });
        assert_eq!(extract_tab_color(&black_rgb, &theme_colors), "#000000");

        // Black selected via spreadsheet theme TEXT swatch
        let black_theme = json!({ "tabColorStyle": { "themeColor": "TEXT" } });
        assert_eq!(extract_tab_color(&black_theme, &theme_colors), "#000000");

        // Empty tabColorStyle (cleared) or absent returns ""
        let no_color = json!({ "title": "DM" });
        assert_eq!(extract_tab_color(&no_color, &theme_colors), "");
        let cleared = json!({ "tabColorStyle": {} });
        assert_eq!(extract_tab_color(&cleared, &theme_colors), "");
    }

    #[test]
    fn address_roundtrip_and_rgb_hex_conversion() {
        assert_eq!(cell_addr(5, 4), "D5");
        assert_eq!(cell_addr(12, 28), "AB12");
        assert_eq!(parse_cell_addr("D5"), Some((5, 4)));
        assert_eq!(parse_cell_addr("AB12"), Some((12, 28)));

        let rgb = hex_to_rgb_json("#ffff00").unwrap();
        assert_eq!(rgb_to_hex(&rgb).as_deref(), Some("#ffff00"));
    }

    #[test]
    fn parses_and_patches_cell_notes_and_drive_comment_tags() {
        let cell = parse_cell_from_google(&json!({ "note": "Kiểm tra số tờ" })).unwrap();
        assert_eq!(cell.note.as_deref(), Some("Kiểm tra số tờ"));
        assert_eq!(cell.text, "");

        let req = build_cell_patch_request(
            123,
            &GoogleCellPatch {
                r: 5,
                c: 4,
                has_value: false,
                value: String::new(),
                formula: false,
                format: None,
                has_note: true,
                note: "Ghi chú mới".into(),
            },
        )
        .unwrap();
        assert_eq!(req["updateCells"]["fields"], "note");
        assert_eq!(req["updateCells"]["rows"][0]["values"][0]["note"], "Ghi chú mới");

        let (sh, addr_s, body) = parse_comment_cell_tag("[1-1!D5] Cần kiểm tra lại ngày ký");
        assert_eq!(sh, "1-1");
        assert_eq!(addr_s, "D5");
        assert_eq!(body, "Cần kiểm tra lại ngày ký");
    }

    #[test]
    fn format_catalog_many_batches_reads_writes_and_retries_429() {
        use rsa::pkcs8::{EncodePrivateKey, LineEnding};
        use std::io::{BufRead, BufReader, Read, Write};
        use std::net::{TcpListener, TcpStream};
        use std::sync::{
            atomic::{AtomicBool, AtomicUsize, Ordering},
            Arc, Mutex,
        };

        let mut rng = rsa::rand_core::OsRng;
        let priv_key = RsaPrivateKey::new(&mut rng, 1024).expect("generate test RSA key");
        let pem = priv_key
            .to_pkcs8_pem(LineEnding::LF)
            .expect("encode PKCS8 PEM")
            .to_string();

        let listener = TcpListener::bind("127.0.0.1:0").expect("bind local mock HTTP");
        let addr = listener.local_addr().unwrap();
        let stop = Arc::new(AtomicBool::new(false));
        let stop_srv = Arc::clone(&stop);
        let requests = Arc::new(Mutex::new(Vec::<(String, String)>::new()));
        let reqs_srv = Arc::clone(&requests);
        let batch_get_attempts = Arc::new(AtomicUsize::new(0));
        let batch_get_attempts_srv = Arc::clone(&batch_get_attempts);
        let batch_update_attempts = Arc::new(AtomicUsize::new(0));
        let batch_update_attempts_srv = Arc::clone(&batch_update_attempts);
        let batch_update_payloads = Arc::new(Mutex::new(Vec::<Value>::new()));
        let payloads_srv = Arc::clone(&batch_update_payloads);
        let expected_aud = format!("http://{addr}/oauth2/token");
        let expected_aud_srv = expected_aud.clone();

        let server = std::thread::spawn(move || {
            for stream in listener.incoming() {
                if stop_srv.load(Ordering::SeqCst) {
                    break;
                }
                let Ok(mut sock) = stream else { break };
                let mut reader = BufReader::new(sock.try_clone().unwrap());
                let mut request_line = String::new();
                if reader.read_line(&mut request_line).unwrap_or(0) == 0 {
                    continue;
                }
                let parts: Vec<&str> = request_line.split_whitespace().collect();
                if parts.len() < 2 {
                    continue;
                }
                let method = parts[0].to_string();
                let target = parts[1].to_string();
                let mut content_len: usize = 0;
                loop {
                    let mut line = String::new();
                    if reader.read_line(&mut line).unwrap_or(0) == 0 {
                        break;
                    }
                    let trimmed = line.trim();
                    if trimmed.is_empty() {
                        break;
                    }
                    if let Some((name, val)) = trimmed.split_once(':') {
                        if name.eq_ignore_ascii_case("Content-Length") {
                            content_len = val.trim().parse().unwrap_or(0);
                        }
                    }
                }
                let mut body = vec![0u8; content_len];
                if content_len > 0 {
                    let _ = reader.read_exact(&mut body);
                }
                reqs_srv.lock().unwrap().push((method.clone(), target.clone()));

                let (status_line, json_body) = if target == "/oauth2/token" {
                    let body_str = String::from_utf8_lossy(&body);
                    let assertion = body_str
                        .split('&')
                        .find_map(|kv| kv.strip_prefix("assertion="))
                        .map(decode_uri_component)
                        .expect("OAuth request missing assertion JWT");
                    let segs: Vec<&str> = assertion.split('.').collect();
                    let claims: Value = serde_json::from_slice(
                        &URL_SAFE_NO_PAD.decode(segs[1]).unwrap(),
                    )
                    .unwrap();
                    assert_eq!(claims["aud"], expected_aud_srv);
                    (
                        "200 OK",
                        json!({ "access_token": "mock-tok", "expires_in": 3600, "token_type": "Bearer" }),
                    )
                } else if target.contains("includeGridData=false") {
                    (
                        "200 OK",
                        json!({
                            "spreadsheetId": "1BatchTestSheetId_01234567",
                            "properties": { "title": "Catalog Batch" },
                            "sheets": [
                                {
                                    "properties": { "sheetId": 11, "title": "1-1", "sheetType": "GRID", "gridProperties": { "rowCount": 50, "columnCount": 10 } },
                                    "merges": [{ "startRowIndex": 0, "endRowIndex": 1, "startColumnIndex": 0, "endColumnIndex": 7 }]
                                },
                                {
                                    "properties": { "sheetId": 12, "title": "1-2", "sheetType": "GRID", "gridProperties": { "rowCount": 50, "columnCount": 10 } }
                                },
                                {
                                    "properties": { "sheetId": 13, "title": "1-3", "sheetType": "GRID", "gridProperties": { "rowCount": 50, "columnCount": 10 } },
                                    "protectedRanges": [{ "range": { "sheetId": 13 } }]
                                },
                                {
                                    "properties": { "sheetId": 14, "title": "1-4", "sheetType": "GRID", "gridProperties": { "rowCount": 50, "columnCount": 10 } },
                                    "merges": [{ "startRowIndex": 4, "endRowIndex": 5, "startColumnIndex": 6, "endColumnIndex": 8 }]
                                }
                            ]
                        }),
                    )
                } else if target.contains("/values:batchGet") {
                    let hit = batch_get_attempts_srv.fetch_add(1, Ordering::SeqCst);
                    if hit == 0 {
                        (
                            "429 Too Many Requests",
                            json!({ "error": { "code": 429, "message": "Quota exceeded for quota group ReadGroup" } }),
                        )
                    } else {
                        (
                            "200 OK",
                            json!({
                                "valueRanges": [
                                    { "range": "'1-1'!A1:G", "values": [["MUC LUC"], [], [], ["STT"], ["1", "0001"], ["2", "0002"]] },
                                    { "range": "'1-2'!A1:G", "values": [["MUC LUC"], [], [], ["STT"], ["1", "0003"]] },
                                    { "range": "'1-4'!A1:G", "values": [["MUC LUC"], [], [], ["STT"], ["1", "0004"]] }
                                ]
                            }),
                        )
                    }
                } else if target.contains(":batchUpdate") {
                    let hit = batch_update_attempts_srv.fetch_add(1, Ordering::SeqCst);
                    if hit == 0 {
                        (
                            "429 Too Many Requests",
                            json!({ "error": { "code": 429, "message": "Quota exceeded for quota group WriteGroup" } }),
                        )
                    } else {
                        let parsed: Value = serde_json::from_slice(&body).unwrap();
                        payloads_srv.lock().unwrap().push(parsed);
                        ("200 OK", json!({ "spreadsheetId": "1BatchTestSheetId_01234567", "replies": [] }))
                    }
                } else {
                    ("404 Not Found", json!({ "error": { "code": 404, "message": "Unexpected path" } }))
                };

                let body_bytes = serde_json::to_vec(&json_body).unwrap();
                let resp_head = format!(
                    "HTTP/1.1 {status_line}\r\nContent-Type: application/json\r\nRetry-After: 0\r\nContent-Length: {}\r\nConnection: close\r\n\r\n",
                    body_bytes.len()
                );
                let _ = sock.write_all(resp_head.as_bytes());
                let _ = sock.write_all(&body_bytes);
                let _ = sock.flush();
            }
        });

        let dir = tempfile::tempdir().unwrap();
        let sa_path = dir.path().join("service-account.json");
        fs::write(
            &sa_path,
            serde_json::to_vec(&json!({
                "type": "service_account",
                "project_id": "test-project",
                "client_email": "test-bot@example.iam.gserviceaccount.com",
                "private_key": pem,
                "token_uri": expected_aud,
            }))
            .unwrap(),
        )
        .unwrap();

        let store = RecentStore::new(dir.path().join("recent.json"));
        let auth = GoogleAuthState::default();
        let reg = GoogleRegistry::default();
        set_service_account_file(&sa_path, &store, &auth).unwrap();

        let api_base = format!("http://{addr}/v4/spreadsheets");
        let wb = open_spreadsheet_with_base(
            "1BatchTestSheetId_01234567",
            None,
            false,
            &store,
            &auth,
            &reg,
            &api_base,
        )
        .unwrap();

        let res = format_catalog_many_with_base(
            &wb.session_id,
            vec![
                "gid:11".into(),
                "gid:12".into(),
                "gid:13".into(),
                "gid:14".into(),
            ],
            GoogleCatalogFormatOptions::default(),
            &store,
            &auth,
            &reg,
            &api_base,
            &[10, 10],
            Duration::from_millis(0),
            Duration::from_millis(0),
        )
        .expect("batched catalog format should succeed after 429 retry");

        stop.store(true, Ordering::SeqCst);
        let _ = TcpStream::connect(addr);
        server.join().unwrap();

        assert_eq!(res.formatted_count, 2);
        assert_eq!(res.formatted_sheets.len(), 2);
        assert_eq!(res.formatted_sheets[0].id, "gid:11");
        assert_eq!(res.formatted_sheets[0].last_row, 6);
        assert_eq!(res.formatted_sheets[1].id, "gid:12");
        assert_eq!(res.formatted_sheets[1].last_row, 5);
        assert_eq!(res.warnings.len(), 2);
        assert!(res.warnings[0].contains("bảo vệ"));
        assert!(res.warnings[1].contains("cột H"));
        assert_eq!(batch_get_attempts.load(Ordering::SeqCst), 2);
        assert_eq!(batch_update_attempts.load(Ordering::SeqCst), 2);

        let payloads = batch_update_payloads.lock().unwrap();
        assert_eq!(payloads.len(), 1);
        let reqs = payloads[0]["requests"].as_array().unwrap();
        assert_eq!(
            reqs.len(),
            31,
            "gid:11 (2 title merges + 13) + gid:12 (3 title merges + 13) = 31 requests"
        );
        let merges_for = |gid: i64| -> Vec<u64> {
            reqs.iter()
                .filter_map(|r| r.get("mergeCells"))
                .filter(|m| m["range"]["sheetId"].as_i64() == Some(gid))
                .filter_map(|m| m["range"]["startRowIndex"].as_u64())
                .collect()
        };
        assert_eq!(merges_for(11), vec![1, 2]);
        assert_eq!(merges_for(12), vec![0, 1, 2]);
    }

    #[test]
    fn renumber_stt_many_batches_reads_writes_and_skips_protected() {
        use rsa::pkcs8::{EncodePrivateKey, LineEnding};
        use std::io::{BufRead, BufReader, Read, Write};
        use std::net::{TcpListener, TcpStream};
        use std::sync::{
            atomic::{AtomicBool, Ordering},
            Arc, Mutex,
        };

        let mut rng = rsa::rand_core::OsRng;
        let priv_key = RsaPrivateKey::new(&mut rng, 1024).expect("generate test RSA key");
        let pem = priv_key
            .to_pkcs8_pem(LineEnding::LF)
            .expect("encode PKCS8 PEM")
            .to_string();

        let listener = TcpListener::bind("127.0.0.1:0").expect("bind local mock HTTP");
        let addr = listener.local_addr().unwrap();
        let stop = Arc::new(AtomicBool::new(false));
        let stop_srv = Arc::clone(&stop);
        let batch_update_payloads = Arc::new(Mutex::new(Vec::<Value>::new()));
        let payloads_srv = Arc::clone(&batch_update_payloads);
        let expected_aud = format!("http://{addr}/oauth2/token");
        let expected_aud_srv = expected_aud.clone();

        let server = std::thread::spawn(move || {
            for stream in listener.incoming() {
                if stop_srv.load(Ordering::SeqCst) {
                    break;
                }
                let Ok(mut sock) = stream else { break };
                let mut reader = BufReader::new(sock.try_clone().unwrap());
                let mut request_line = String::new();
                if reader.read_line(&mut request_line).unwrap_or(0) == 0 {
                    continue;
                }
                let parts: Vec<&str> = request_line.split_whitespace().collect();
                if parts.len() < 2 {
                    continue;
                }
                let target = parts[1].to_string();
                let mut content_len: usize = 0;
                loop {
                    let mut line = String::new();
                    if reader.read_line(&mut line).unwrap_or(0) == 0 {
                        break;
                    }
                    let trimmed = line.trim();
                    if trimmed.is_empty() {
                        break;
                    }
                    if let Some((name, val)) = trimmed.split_once(':') {
                        if name.eq_ignore_ascii_case("Content-Length") {
                            content_len = val.trim().parse().unwrap_or(0);
                        }
                    }
                }
                let mut body = vec![0u8; content_len];
                if content_len > 0 {
                    let _ = reader.read_exact(&mut body);
                }

                let json_body = if target == "/oauth2/token" {
                    let body_str = String::from_utf8_lossy(&body);
                    let assertion = body_str
                        .split('&')
                        .find_map(|kv| kv.strip_prefix("assertion="))
                        .map(decode_uri_component)
                        .expect("OAuth request missing assertion JWT");
                    let segs: Vec<&str> = assertion.split('.').collect();
                    let claims: Value = serde_json::from_slice(
                        &URL_SAFE_NO_PAD.decode(segs[1]).unwrap(),
                    )
                    .unwrap();
                    assert_eq!(claims["aud"], expected_aud_srv);
                    json!({ "access_token": "mock-tok", "expires_in": 3600, "token_type": "Bearer" })
                } else if target.contains("includeGridData=false") {
                    json!({
                        "spreadsheetId": "1SttBatchTestId_01234567",
                        "properties": { "title": "STT Batch" },
                        "sheets": [
                            { "properties": { "sheetId": 21, "title": "39A-144_1", "sheetType": "GRID", "gridProperties": { "rowCount": 50, "columnCount": 8 } } },
                            { "properties": { "sheetId": 22, "title": "39A-144_2", "sheetType": "GRID", "gridProperties": { "rowCount": 50, "columnCount": 8 } }, "protectedRanges": [{ "range": { "sheetId": 22 } }] }
                        ]
                    })
                } else if target.contains("/values:batchGet") {
                    json!({
                        "valueRanges": [
                            {
                                "range": "'39A-144_1'!A1:F",
                                "values": [
                                    ["MỤC LỤC"],
                                    ["Số hồ sơ: 39A-144_1"],
                                    ["Năm: 2017"],
                                    ["STT", "Số, ký hiệu"],
                                    ["1", "01/QĐ"],
                                    ["", "02/QĐ"],
                                    ["5", "03/QĐ"]
                                ]
                            }
                        ]
                    })
                } else {
                    let parsed: Value = serde_json::from_slice(&body).unwrap();
                    payloads_srv.lock().unwrap().push(parsed);
                    json!({ "spreadsheetId": "1SttBatchTestId_01234567", "replies": [] })
                };

                let body_bytes = serde_json::to_vec(&json_body).unwrap();
                let resp_head = format!(
                    "HTTP/1.1 200 OK\r\nContent-Type: application/json\r\nContent-Length: {}\r\nConnection: close\r\n\r\n",
                    body_bytes.len()
                );
                let _ = sock.write_all(resp_head.as_bytes());
                let _ = sock.write_all(&body_bytes);
                let _ = sock.flush();
            }
        });

        let dir = tempfile::tempdir().unwrap();
        let sa_path = dir.path().join("service-account.json");
        fs::write(
            &sa_path,
            serde_json::to_vec(&json!({
                "type": "service_account",
                "project_id": "test-project",
                "client_email": "test-bot@example.iam.gserviceaccount.com",
                "private_key": pem,
                "token_uri": expected_aud,
            }))
            .unwrap(),
        )
        .unwrap();

        let store = RecentStore::new(dir.path().join("recent.json"));
        let auth = GoogleAuthState::default();
        let reg = GoogleRegistry::default();
        set_service_account_file(&sa_path, &store, &auth).unwrap();

        let api_base = format!("http://{addr}/v4/spreadsheets");
        let wb = open_spreadsheet_with_base(
            "1SttBatchTestId_01234567",
            None,
            false,
            &store,
            &auth,
            &reg,
            &api_base,
        )
        .unwrap();

        let res = renumber_stt_many_with_base(
            &wb.session_id,
            vec!["gid:21".into(), "gid:22".into()],
            &store,
            &auth,
            &reg,
            &api_base,
            &[10],
            Duration::from_millis(0),
            Duration::from_millis(0),
        )
        .expect("renumber_stt_many_with_base should succeed");

        stop.store(true, Ordering::SeqCst);
        let _ = TcpStream::connect(addr);
        server.join().unwrap();

        assert_eq!(res.updated_sheet_count, 1);
        assert_eq!(res.updated_cell_count, 2);
        assert_eq!(res.updated_sheets[0].changes[0].r, 6);
        assert_eq!(res.updated_sheets[0].changes[0].value, "2");
        assert_eq!(res.updated_sheets[0].changes[1].r, 7);
        assert_eq!(res.updated_sheets[0].changes[1].value, "3");
        assert_eq!(res.warnings.len(), 1);
        assert!(res.warnings[0].contains("bảo vệ"));

        let payloads = batch_update_payloads.lock().unwrap();
        assert_eq!(payloads.len(), 1);
        let reqs = payloads[0]["requests"].as_array().unwrap();
        assert_eq!(reqs.len(), 2);
    }

    #[test]
    fn set_columns_visible_many_batches_requests_and_skips_protected_or_narrow() {
        use rsa::pkcs8::{EncodePrivateKey, LineEnding};
        use std::io::{BufRead, BufReader, Read, Write};
        use std::net::{TcpListener, TcpStream};
        use std::sync::{
            atomic::{AtomicBool, Ordering},
            Arc, Mutex,
        };

        let mut rng = rsa::rand_core::OsRng;
        let priv_key = RsaPrivateKey::new(&mut rng, 1024).expect("generate test RSA key");
        let pem = priv_key
            .to_pkcs8_pem(LineEnding::LF)
            .expect("encode PKCS8 PEM")
            .to_string();

        let listener = TcpListener::bind("127.0.0.1:0").expect("bind local mock HTTP");
        let addr = listener.local_addr().unwrap();
        let stop = Arc::new(AtomicBool::new(false));
        let stop_srv = Arc::clone(&stop);
        let batch_update_payloads = Arc::new(Mutex::new(Vec::<Value>::new()));
        let payloads_srv = Arc::clone(&batch_update_payloads);
        let expected_aud = format!("http://{addr}/oauth2/token");
        let expected_aud_srv = expected_aud.clone();

        let server = std::thread::spawn(move || {
            for stream in listener.incoming() {
                if stop_srv.load(Ordering::SeqCst) {
                    break;
                }
                let Ok(mut sock) = stream else { break };
                let mut reader = BufReader::new(sock.try_clone().unwrap());
                let mut request_line = String::new();
                if reader.read_line(&mut request_line).unwrap_or(0) == 0 {
                    continue;
                }
                let parts: Vec<&str> = request_line.split_whitespace().collect();
                if parts.len() < 2 {
                    continue;
                }
                let target = parts[1].to_string();
                let mut content_len: usize = 0;
                loop {
                    let mut line = String::new();
                    if reader.read_line(&mut line).unwrap_or(0) == 0 {
                        break;
                    }
                    let trimmed = line.trim();
                    if trimmed.is_empty() {
                        break;
                    }
                    if let Some((name, val)) = trimmed.split_once(':') {
                        if name.eq_ignore_ascii_case("Content-Length") {
                            content_len = val.trim().parse().unwrap_or(0);
                        }
                    }
                }
                let mut body = vec![0u8; content_len];
                if content_len > 0 {
                    let _ = reader.read_exact(&mut body);
                }

                let json_body = if target == "/oauth2/token" {
                    let body_str = String::from_utf8_lossy(&body);
                    let assertion = body_str
                        .split('&')
                        .find_map(|kv| kv.strip_prefix("assertion="))
                        .map(decode_uri_component)
                        .expect("OAuth request missing assertion JWT");
                    let segs: Vec<&str> = assertion.split('.').collect();
                    let claims: Value = serde_json::from_slice(
                        &URL_SAFE_NO_PAD.decode(segs[1]).unwrap(),
                    )
                    .unwrap();
                    assert_eq!(claims["aud"], expected_aud_srv);
                    json!({ "access_token": "mock-tok", "expires_in": 3600, "token_type": "Bearer" })
                } else if target.contains("includeGridData=false") {
                    json!({
                        "spreadsheetId": "1ColsBatchTestId_0123456",
                        "properties": { "title": "Cols Batch" },
                        "sheets": [
                            { "properties": { "sheetId": 31, "title": "39A-144_1", "sheetType": "GRID", "gridProperties": { "rowCount": 50, "columnCount": 8 } } },
                            { "properties": { "sheetId": 32, "title": "39A-144_2", "sheetType": "GRID", "gridProperties": { "rowCount": 50, "columnCount": 7 } } },
                            { "properties": { "sheetId": 33, "title": "39A-144_3", "sheetType": "GRID", "gridProperties": { "rowCount": 50, "columnCount": 8 } }, "protectedRanges": [{ "range": { "sheetId": 33 } }] }
                        ]
                    })
                } else {
                    let parsed: Value = serde_json::from_slice(&body).unwrap();
                    payloads_srv.lock().unwrap().push(parsed);
                    json!({ "spreadsheetId": "1ColsBatchTestId_0123456", "replies": [] })
                };

                let body_bytes = serde_json::to_vec(&json_body).unwrap();
                let resp_head = format!(
                    "HTTP/1.1 200 OK\r\nContent-Type: application/json\r\nContent-Length: {}\r\nConnection: close\r\n\r\n",
                    body_bytes.len()
                );
                let _ = sock.write_all(resp_head.as_bytes());
                let _ = sock.write_all(&body_bytes);
                let _ = sock.flush();
            }
        });

        let dir = tempfile::tempdir().unwrap();
        let sa_path = dir.path().join("service-account.json");
        fs::write(
            &sa_path,
            serde_json::to_vec(&json!({
                "type": "service_account",
                "project_id": "test-project",
                "client_email": "test-bot@example.iam.gserviceaccount.com",
                "private_key": pem,
                "token_uri": expected_aud,
            }))
            .unwrap(),
        )
        .unwrap();

        let store = RecentStore::new(dir.path().join("recent.json"));
        let auth = GoogleAuthState::default();
        let reg = GoogleRegistry::default();
        set_service_account_file(&sa_path, &store, &auth).unwrap();

        let api_base = format!("http://{addr}/v4/spreadsheets");
        let wb = open_spreadsheet_with_base(
            "1ColsBatchTestId_0123456",
            None,
            false,
            &store,
            &auth,
            &reg,
            &api_base,
        )
        .unwrap();

        let hide_res = set_columns_visible_many_with_base(
            &wb.session_id,
            vec!["gid:31".into(), "gid:32".into(), "gid:33".into()],
            vec![7, 8],
            false,
            &store,
            &auth,
            &reg,
            &api_base,
            &[10],
            Duration::from_millis(0),
        )
        .expect("hide columns G & H should succeed");

        let show_res = set_columns_visible_many_with_base(
            &wb.session_id,
            vec!["gid:31".into()],
            vec![7, 8],
            true,
            &store,
            &auth,
            &reg,
            &api_base,
            &[10],
            Duration::from_millis(0),
        )
        .expect("show columns G & H should succeed");

        stop.store(true, Ordering::SeqCst);
        let _ = TcpStream::connect(addr);
        server.join().unwrap();

        assert_eq!(hide_res.updated_sheet_count, 2);
        assert_eq!(hide_res.updated_column_count, 3);
        assert_eq!(hide_res.warnings.len(), 1);
        assert!(hide_res.warnings[0].contains("bảo vệ"));
        assert_eq!(show_res.updated_sheet_count, 1);
        assert_eq!(show_res.updated_column_count, 2);

        let payloads = batch_update_payloads.lock().unwrap();
        assert_eq!(payloads.len(), 2);
        let hide_reqs = payloads[0]["requests"].as_array().unwrap();
        assert_eq!(hide_reqs.len(), 3);
        assert_eq!(hide_reqs[0]["updateDimensionProperties"]["properties"]["hiddenByUser"], true);
        let show_reqs = payloads[1]["requests"].as_array().unwrap();
        assert_eq!(show_reqs.len(), 2);
        assert_eq!(show_reqs[0]["updateDimensionProperties"]["properties"]["hiddenByUser"], false);
    }

    #[test]
    fn move_dimension_deserializes_from_camel_case_json() {
        let mut temp_gids = HashMap::new();
        temp_gids.insert("gid:42".to_string(), 42);
        let parsed: GoogleSyncOp = serde_json::from_value(json!({
            "op": "moveDimension",
            "sheetId": "gid:42",
            "dimension": "COLUMNS",
            "startIndex": 1,
            "endIndex": 3,
            "destinationIndex": 5
        }))
        .expect("should deserialize MoveDimension");
        match parsed {
            GoogleSyncOp::MoveDimension {
                sheet_id,
                dimension,
                start_index,
                end_index,
                destination_index,
            } => {
                assert_eq!(resolve_sheet_gid(&sheet_id, &temp_gids).unwrap(), 42);
                assert_eq!(dimension, "COLUMNS");
                assert_eq!((start_index, end_index, destination_index), (1, 3, 5));
            }
            other => panic!("unexpected op: {other:?}"),
        }
    }
}
