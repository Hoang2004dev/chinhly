mod catalog;
mod excel_upload;
mod format_batch;
mod highlights;
mod issue_report;
#[cfg(test)]
mod read_tests;
mod serials;
mod sort_tabs;
pub(crate) use catalog::CatalogTab;
pub(crate) use excel_upload::{ExcelUpload, ExcelUploadResult};
pub(crate) use format_batch::CatalogFormatItem;
pub(crate) use highlights::{HighlightBatch, HighlightSheet};
pub(crate) use issue_report::{IssueReport, IssueReportResult};
pub(crate) use serials::{SerialBatch, SerialSheet};

use crate::{
    google_auth::GoogleAuthManager,
    gsheet_catalog::{plan_catalog_format, CatalogFormatOptions, CatalogFormatReport},
    gsheet_grid::GridOperation,
    gsheet_model::{
        a1_cell, a1_sheet_cell, map_grid_sheet, map_poll_values, map_print_tabs, map_spreadsheet_info,
        map_tab_names, parse_sheet_url, plan_batch_tab_colors, plan_clear_tab_colors, quote_sheet_title,
        BatchTabColorResult, CellUpdate, GSheetData, GSheetInfo, PollCell, PrintTabInfo,
        TabColorExpectation, TabColorResult, TabNameInfo,
    },
};
use serde::Serialize;
use serde_json::{json, Value};
use std::{
    collections::HashMap,
    sync::{
        atomic::{AtomicBool, Ordering},
        Arc,
    },
    time::Duration,
};

const SHEETS_API_BASE: &str = "https://sheets.googleapis.com/v4/spreadsheets";
const SHEETS_EXPORT_BASE: &str = "https://docs.google.com/spreadsheets/d";
// In 2 mặt: A4, khổ dọc, vừa chiều rộng, lề trên/trái/phải 1 cm, dưới 0.5 cm (quy đổi sang inch); tắt đầu/chân trang và lưới.
const PDF_EXPORT_PARAMS: [(&str, &str); 19] = [
    ("format", "pdf"),
    ("exportFormat", "pdf"),
    ("size", "A4"),
    ("portrait", "true"),
    ("scale", "2"),
    ("fitw", "true"),
    ("top_margin", "0.3937"),
    ("bottom_margin", "0.1969"),
    ("left_margin", "0.3937"),
    ("right_margin", "0.3937"),
    ("gridlines", "false"),
    ("sheetnames", "false"),
    ("printtitle", "false"),
    ("pagenum", "UNDEFINED"),
    ("printdate", "false"),
    ("printtime", "false"),
    ("fzr", "false"),
    ("fzc", "false"),
    ("attachment", "false"),
];
const PDF_EXPORT_ATTEMPTS: u64 = 4;
const PDF_EXPORT_TIMEOUT: Duration = Duration::from_secs(120);
const TAB_META_FIELDS: &str = "spreadsheetId,properties(title,spreadsheetTheme(themeColors(colorType,color))),sheets(properties(sheetId,title,index,hidden,tabColorStyle,tabColor))";
const TAB_NAMES_FIELDS: &str = "spreadsheetId,sheets(properties(sheetId,title,hidden))";
const DRIVE_API_BASE: &str = "https://www.googleapis.com/drive/v3/files";
const WRITE_TIMEOUT: Duration = Duration::from_secs(20);

// Leave room for another attempt after a slow response, but bound the whole
// read (token refresh, backoff and body included). Drive is only a change hint.
#[derive(Clone, Copy)]
struct ReadLimits {
    attempt: Duration,
    total: Duration,
    // Polls run again by themselves; replaying them after a 429 only burns the shared quota.
    retry_rate_limit: bool,
}
const SHEET_READ: ReadLimits = ReadLimits {
    attempt: Duration::from_secs(30),
    total: Duration::from_secs(65),
    retry_rate_limit: true,
};
const TAB_META_READ: ReadLimits = ReadLimits {
    attempt: Duration::from_secs(12),
    total: Duration::from_secs(30),
    retry_rate_limit: true,
};
const SHEET_POLL: ReadLimits = ReadLimits {
    retry_rate_limit: false,
    ..SHEET_READ
};
const DRIVE_PROBE: ReadLimits = ReadLimits {
    attempt: Duration::from_secs(5),
    total: Duration::from_secs(12),
    retry_rate_limit: false,
};
const STYLE_FIELDS: &str = "horizontalAlignment,verticalAlignment,wrapStrategy,backgroundColor,backgroundColorStyle,textFormat(fontFamily,fontSize,bold,italic,underline,foregroundColor,foregroundColorStyle)";
const COMMENT_POST_FIELDS: &str = "postId,content,createTime,updateTime,deleted,commentAction,author(displayName,me,anonymous)";

fn sheet_read_fields() -> String {
    format!(
        "properties(defaultFormat({STYLE_FIELDS},borders),spreadsheetTheme(primaryFontFamily,themeColors(colorType,color))),\
         comments(commentId,anchorId,status,plainTextQuote,headPost({COMMENT_POST_FIELDS}),replies({COMMENT_POST_FIELDS})),\
         sheets(properties(sheetId,title,tabColorStyle,tabColor,gridProperties),commentAnchors(anchorId,range),merges,\
         protectedRanges(range,warningOnly,requestingUserCanEdit,unprotectedRanges),\
         data(startRow,startColumn,columnMetadata(pixelSize,hiddenByUser,hiddenByFilter),\
         rowMetadata(pixelSize,hiddenByUser,hiddenByFilter),rowData(values(userEnteredValue,formattedValue,note,\
         effectiveFormat({STYLE_FIELDS},borders,numberFormat(type)),userEnteredFormat({STYLE_FIELDS})))))"
    )
}

fn fast_poll_fields() -> &'static str {
    "properties(spreadsheetTheme(themeColors(colorType,color))),\
     sheets(properties(sheetId,title,tabColorStyle,tabColor,gridProperties),merges,\
     data(startRow,startColumn,rowData(values(userEnteredValue,formattedValue,note,effectiveFormat(numberFormat(type))))))"
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct SheetActionResult {
    pub new_sheet_id: Option<String>,
}

// Google interprets updated sheet indexes against the original order, before removal.
// The UI shows only visible tabs, so translate its target into the full sheet order.
fn sheet_action_request(
    sheet_id: i64,
    action: &str,
    value: &Value,
    metadata: &Value,
    expected_target_id: Option<i64>,
) -> Result<Option<Value>, String> {
    let sheets = metadata
        .get("sheets")
        .and_then(Value::as_array)
        .ok_or("Google Sheet không có danh sách sheet.")?;
    let mut tabs = Vec::new();
    for sheet in sheets {
        let props = sheet
            .get("properties")
            .ok_or("Thông tin sheet không hợp lệ.")?;
        let id = props
            .get("sheetId")
            .map(|v| v.as_i64().ok_or("Mã sheet không hợp lệ."))
            .transpose()?
            .unwrap_or(0);
        let index = props
            .get("index")
            .map(|v| v.as_u64().ok_or("Vị trí sheet không hợp lệ."))
            .transpose()?
            .unwrap_or(0);
        let hidden = props
            .get("hidden")
            .and_then(Value::as_bool)
            .unwrap_or(false);
        tabs.push((id, index, hidden));
    }
    tabs.sort_by_key(|tab| tab.1);
    let source = tabs
        .iter()
        .find(|tab| tab.0 == sheet_id && !tab.2)
        .ok_or("Không tìm thấy sheet hiển thị. Hãy tải lại danh sách sheet.")?;
    let visible: Vec<_> = tabs.iter().filter(|tab| !tab.2).collect();
    let request = match action {
        "rename" | "clone" => {
            let name = value
                .as_str()
                .map(str::trim)
                .filter(|s| !s.is_empty())
                .ok_or("Tên sheet không được để trống.")?;
            if action == "rename" {
                json!({"updateSheetProperties": {"properties": {"sheetId": sheet_id, "title": name}, "fields": "title"}})
            } else {
                json!({"duplicateSheet": {"sourceSheetId": sheet_id, "insertSheetIndex": source.1 + 1, "newSheetName": name}})
            }
        }
        "move" => {
            let target = value
                .as_u64()
                .and_then(|n| usize::try_from(n).ok())
                .and_then(|n| visible.get(n))
                .ok_or("Vị trí sheet không hợp lệ.")?;
            if Some(target.0) != expected_target_id {
                return Err("Danh sách sheet đã thay đổi. Hãy tải lại trước khi di chuyển.".into());
            }
            if target.0 == sheet_id {
                return Ok(None);
            }
            let index = target.1 + u64::from(target.1 > source.1);
            json!({"updateSheetProperties": {"properties": {"sheetId": sheet_id, "index": index}, "fields": "index"}})
        }
        "color" => {
            let color = value.as_str().ok_or("Màu tab không hợp lệ.")?;
            if color.is_empty() {
                json!({"updateSheetProperties": {"properties": {"sheetId": sheet_id}, "fields": "tabColorStyle,tabColor"}})
            } else {
                let b = color.as_bytes();
                if b.len() != 7 || b[0] != b'#' || !b[1..].iter().all(u8::is_ascii_hexdigit) {
                    return Err("Màu tab không hợp lệ.".into());
                }
                let channel = |start| {
                    u8::from_str_radix(&color[start..start + 2], 16).unwrap() as f64 / 255.0
                };
                json!({"updateSheetProperties": {"properties": {"sheetId": sheet_id, "tabColorStyle": {"rgbColor": {"red": channel(1), "green": channel(3), "blue": channel(5)}}}, "fields": "tabColorStyle"}})
            }
        }
        "delete" => {
            if visible.len() <= 1 {
                return Err("Phải giữ lại ít nhất một sheet hiển thị.".into());
            }
            json!({"deleteSheet": {"sheetId": sheet_id}})
        }
        _ => return Err("Thao tác sheet không hợp lệ.".into()),
    };
    Ok(Some(request))
}

// Exponential backoff (0.6s, 1.2s, 2.4s) with a small jitter; honours Retry-After up to 8s.
fn retry_delay(attempt: u32, retry_after_secs: Option<u64>) -> Duration {
    if let Some(secs) = retry_after_secs {
        return Duration::from_secs(secs.min(8));
    }
    let base = 600u64.saturating_mul(1u64 << (attempt.saturating_sub(1)).min(4));
    let jitter = (std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .map(|d| d.subsec_millis() as u64)
        .unwrap_or(0))
        % 250;
    Duration::from_millis(base + jitter)
}

// The Sheets quota refills over a minute, so sub-second retries of a 429 only add load.
// Waits 2s, 4s, 8s plus up to 1s of jitter; honours Retry-After up to 8s.
fn rate_limit_delay(attempt: u32, retry_after_secs: Option<u64>) -> Duration {
    let secs = retry_after_secs.unwrap_or(1u64 << attempt.min(3)).min(8);
    let jitter = std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .map(|d| d.subsec_millis() as u64)
        .unwrap_or(0);
    Duration::from_millis(secs * 1000 + jitter)
}

pub struct GoogleSheetsApi {
    auth: Arc<GoogleAuthManager>,
    http: reqwest::Client,
    drive_unavailable: AtomicBool,
}

impl GoogleSheetsApi {
    pub fn new(auth: Arc<GoogleAuthManager>) -> Self {
        let http = reqwest::Client::builder()
            .timeout(WRITE_TIMEOUT)
            .user_agent(concat!("DoiChieuExcelPDF/", env!("CARGO_PKG_VERSION"), " (gzip)"))
            .connect_timeout(Duration::from_secs(10))
            .tcp_nodelay(true)
            .tcp_keepalive(Some(Duration::from_secs(20)))
            .http2_keep_alive_interval(Some(Duration::from_secs(20)))
            .http2_keep_alive_timeout(Duration::from_secs(10))
            .http2_keep_alive_while_idle(true)
            .pool_idle_timeout(Duration::from_secs(25))
            .gzip(true)
            .build()
            .expect("Không khởi tạo được Google Sheets HTTP client");
        Self {
            auth,
            http,
            drive_unavailable: AtomicBool::new(false),
        }
    }

    pub fn reset_drive_probe(&self) {
        self.drive_unavailable.store(false, Ordering::Relaxed);
    }

    async fn get_authed(&self, url: &str) -> Result<Value, String> {
        self.read_authed(self.http.get(url), SHEET_READ).await
    }

    async fn read_authed(
        &self,
        request: reqwest::RequestBuilder,
        limits: ReadLimits,
    ) -> Result<Value, String> {
        tokio::time::timeout(limits.total, async {
            let token = self.auth.valid_access_token(false).await?;
            self.send_with_retry(request.timeout(limits.attempt), token, limits.retry_rate_limit).await
        })
        .await
        .map_err(|_| "NETWORK: Google phản hồi quá chậm. Hãy kiểm tra kết nối và thử lại.".to_string())?
    }

    async fn write_authed(&self, request: reqwest::RequestBuilder) -> Result<Value, String> {
        let token = self.auth.valid_access_token(false).await?;
        self.send_with_retry(request, token, true).await
    }

    async fn send_with_retry(
        &self,
        builder: reqwest::RequestBuilder,
        mut token: String,
        retry_rate_limit: bool,
    ) -> Result<Value, String> {
        const MAX_TRANSIENT_RETRIES: u32 = 3;
        let mut auth_retried = false;
        let mut transient: u32 = 0;
        loop {
            let request = builder
                .try_clone()
                .ok_or("Không thể tạo lại yêu cầu Google Sheets.")?
                .bearer_auth(&token)
                .build()
                .map_err(|e| format!("NETWORK: Không tạo được yêu cầu Google Sheets ({e})."))?;
            // getByDataFilter is a read even though its filters travel in a POST body.
            // values:batchUpdate only writes explicit A1 cell values (idempotent overwrite).
            // Never replay :batchUpdate after a timeout, broken body or server error.
            let read = request.method() == reqwest::Method::GET
                || (request.method() == reqwest::Method::POST
                    && request.url().path().ends_with(":getByDataFilter"));
            let idempotent_values = request.method() == reqwest::Method::POST
                && request.url().path().ends_with("/values:batchUpdate");
            let can_retry_transient = read || idempotent_values;
            let resp = match self.http.execute(request).await {
                Ok(resp) => resp,
                Err(e) => {
                    if (can_retry_transient || e.is_connect()) && transient < MAX_TRANSIENT_RETRIES {
                        transient += 1;
                        tokio::time::sleep(retry_delay(transient, None)).await;
                        continue;
                    }
                    return Err(format!(
                        "NETWORK: Không kết nối được tới Google Sheets ({}).",
                        e.without_url()
                    ));
                }
            };

            let status = resp.status();
            if status.as_u16() == 401 && !auth_retried {
                auth_retried = true;
                token = self.auth.valid_access_token(true).await?;
                continue;
            }
            // 429 means the request was not applied, so it is safe to replay for every method.
            let rate_limited = status.as_u16() == 429;
            let retriable = (rate_limited && retry_rate_limit)
                || (can_retry_transient && (status.as_u16() == 408 || status.is_server_error()));
            if retriable && transient < MAX_TRANSIENT_RETRIES {
                transient += 1;
                let retry_after = resp
                    .headers()
                    .get(reqwest::header::RETRY_AFTER)
                    .and_then(|v| v.to_str().ok())
                    .and_then(|v| v.trim().parse::<u64>().ok());
                tokio::time::sleep(if rate_limited {
                    rate_limit_delay(transient, retry_after)
                } else {
                    retry_delay(transient, retry_after)
                }).await;
                continue;
            }

            let json_val = match resp.json::<Value>().await {
                Ok(json) => json,
                // Preserve the HTTP error category even if a proxy returned HTML.
                Err(_) if !status.is_success() => Value::Null,
                Err(_) if can_retry_transient && transient < MAX_TRANSIENT_RETRIES => {
                    transient += 1;
                    tokio::time::sleep(retry_delay(transient, None)).await;
                    continue;
                }
                Err(e) => {
                    return Err(format!(
                        "NETWORK: Lỗi đọc phản hồi Google Sheets ({}).",
                        e.without_url()
                    ));
                }
            };

            if status.is_success() {
                return Ok(json_val);
            }

            let api_msg = json_val
                .pointer("/error/message")
                .and_then(Value::as_str)
                .unwrap_or("");
            return Err(match status.as_u16() {
                401 => "AUTH: Không xác thực được tài khoản dịch vụ Google. Hãy kiểm tra khóa và cấu hình.".into(),
                403 => format!(
                    "PERMISSION: Tài khoản không có quyền truy cập hoặc sửa ô này trên Google Sheet.{}",
                    if api_msg.is_empty() { String::new() } else { format!(" ({api_msg})") }
                ),
                400 => format!(
                    "PERMISSION: Dữ liệu hoặc vùng ô không hợp lệ / đang bị bảo vệ.{}",
                    if api_msg.is_empty() { String::new() } else { format!(" ({api_msg})") }
                ),
                404 => "Không tìm thấy Google Sheet. Kiểm tra lại đường link hoặc quyền chia sẻ.".into(),
                408 => "NETWORK: Google không phản hồi kịp thời.".into(),
                429 => "RATE_LIMIT: Đang vượt giới hạn tốc độ tạm thời của Google Sheets. Thử lại sau vài giây.".into(),
                code if code >= 500 => format!("NETWORK: Máy chủ Google Sheets tạm thời gặp lỗi ({code})."),
                code => format!(
                    "Lỗi Google Sheets ({code}){}",
                    if api_msg.is_empty() { String::new() } else { format!(": {api_msg}") }
                ),
            });
        }
    }

    pub async fn open(&self, url: &str) -> Result<GSheetInfo, String> {
        let parsed = parse_sheet_url(url)?;
        let body = self.spreadsheet_metadata(&parsed.spreadsheet_id).await?;
        map_spreadsheet_info(&body, parsed.gid)
    }

    async fn spreadsheet_metadata(&self, spreadsheet_id: &str) -> Result<Value, String> {
        let mut endpoint = url::Url::parse(&format!("{SHEETS_API_BASE}/{spreadsheet_id}"))
            .map_err(|e| format!("Đường dẫn API không hợp lệ: {e}"))?;
        endpoint.query_pairs_mut().append_pair(
            "fields",
            "spreadsheetId,properties(title,spreadsheetTheme(themeColors(colorType,color))),sheets(properties(sheetId,title,index,hidden,tabColorStyle,tabColor,gridProperties))",
        );
        self.get_authed(endpoint.as_str()).await
    }

    pub(super) async fn tab_names_metadata(&self, spreadsheet_id: &str) -> Result<Value, String> {
        let mut endpoint = url::Url::parse(&format!("{SHEETS_API_BASE}/{spreadsheet_id}"))
            .map_err(|e| format!("Đường dẫn API không hợp lệ: {e}"))?;
        endpoint.query_pairs_mut().append_pair("fields", TAB_NAMES_FIELDS);
        self.read_authed(self.http.get(endpoint.as_str()), TAB_META_READ).await
    }

    pub async fn sheet_action(
        &self,
        spreadsheet_id: &str,
        sheet_id: &str,
        action: &str,
        value: &Value,
        target_sheet_id: Option<&str>,
    ) -> Result<SheetActionResult, String> {
        let parsed = parse_sheet_url(spreadsheet_id)?;
        if parsed.spreadsheet_id != spreadsheet_id {
            return Err("Mã bảng tính không hợp lệ.".into());
        }
        let sheet_id = sheet_id
            .parse::<i32>()
            .ok()
            .filter(|n| *n >= 0)
            .ok_or("Mã sheet không hợp lệ.")? as i64;
        let expected_target_id = target_sheet_id
            .map(|id| {
                id.parse::<i32>()
                    .ok()
                    .filter(|n| *n >= 0)
                    .map(i64::from)
                    .ok_or("Mã sheet đích không hợp lệ.")
            })
            .transpose()?;
        let mut metadata_url = url::Url::parse(&format!("{SHEETS_API_BASE}/{spreadsheet_id}"))
            .map_err(|e| format!("Đường dẫn API không hợp lệ: {e}"))?;
        metadata_url
            .query_pairs_mut()
            .append_pair("fields", "sheets(properties(sheetId,index,hidden))");
        let metadata_url = metadata_url.to_string();
        let metadata = self.get_authed(&metadata_url).await?;
        let Some(request) =
            sheet_action_request(sheet_id, action, value, &metadata, expected_target_id)?
        else {
            return Ok(SheetActionResult { new_sheet_id: None });
        };
        let endpoint = format!("{SHEETS_API_BASE}/{spreadsheet_id}:batchUpdate");
        let payload = json!({"requests": [request]});
        let body = self.write_authed(self.http.post(&endpoint).json(&payload)).await
            .map_err(|e| if e.starts_with("NETWORK:") {
                format!("OUTCOME_UNKNOWN: Chưa xác định thao tác sheet đã được áp dụng hay chưa. Hãy tải lại danh sách sheet và kiểm tra trước khi thử lại. ({e})")
            } else { e })?;
        let new_sheet_id = if action == "clone" {
            Some(body.pointer("/replies/0/duplicateSheet/properties/sheetId")
                .and_then(Value::as_i64).ok_or("OUTCOME_UNKNOWN: Google đã nhận yêu cầu nhân bản nhưng không trả mã sheet mới. Hãy tải lại danh sách sheet và kiểm tra trước khi thử lại.")?.to_string())
        } else {
            None
        };
        Ok(SheetActionResult { new_sheet_id })
    }

    pub async fn grid_update(
        &self,
        spreadsheet_id: &str,
        sheet_id: &str,
        operations: &[GridOperation],
    ) -> Result<(), String> {
        if parse_sheet_url(spreadsheet_id)?.spreadsheet_id != spreadsheet_id {
            return Err("Mã bảng tính không hợp lệ.".into());
        }
        let sheet = sheet_id.parse::<i32>().ok().filter(|id| *id >= 0).ok_or("Mã sheet không hợp lệ.")?;
        let requests: Vec<_> = operations.iter().map(|op| op.request(sheet)).collect::<Result<_, _>>()?;
        if requests.is_empty() {
            return Ok(());
        }
        let endpoint = format!("{SHEETS_API_BASE}/{spreadsheet_id}:batchUpdate");
        let body = json!({"requests": requests});
        let body = self.write_authed(self.http.post(&endpoint).json(&body))
            .await
            .map_err(|e| if e.starts_with("NETWORK:") {
                format!("OUTCOME_UNKNOWN: Hãy tải lại Google Sheet để kiểm tra thao tác đã được áp dụng hay chưa. ({e})")
            } else { e })?;
        if body.get("commentUpdateState").and_then(Value::as_str) == Some("ALL_FAILED_UNKNOWN_REASON") {
            // Comments are not atomic with the other edits in the same batch.
            return Err("COMMENT_FAILED: Không thể cập nhật bình luận trên Google Sheet. Hãy tải lại và kiểm tra quyền bình luận.".into());
        }
        Ok(())
    }

    /// Chuẩn hóa toàn bộ tab mục lục theo mẫu `01-01`. `apply=false` chỉ kiểm tra (dry-run).
    pub async fn format_catalog(
        &self,
        spreadsheet_id: &str,
        sheet_id: &str,
        sheet_title: &str,
        options: CatalogFormatOptions,
        apply: bool,
    ) -> Result<CatalogFormatReport, String> {
        if parse_sheet_url(spreadsheet_id)?.spreadsheet_id != spreadsheet_id {
            return Err("Mã bảng tính không hợp lệ.".into());
        }
        let expected_id = sheet_id
            .parse::<i64>()
            .ok()
            .filter(|id| *id >= 0)
            .ok_or("Mã sheet không hợp lệ.")?;
        let mut endpoint = url::Url::parse(&format!("{SHEETS_API_BASE}/{spreadsheet_id}"))
            .map_err(|e| format!("Đường dẫn API không hợp lệ: {e}"))?;
        endpoint
            .query_pairs_mut()
            .append_pair("ranges", &quote_sheet_title(sheet_title))
            .append_pair("includeGridData", "true")
            .append_pair("fields", &options.read_fields());
        let endpoint_str = endpoint.to_string();
        let body = self.get_authed(&endpoint_str).await?;
        let sheet = body
            .pointer("/sheets/0")
            .ok_or("Không đọc được sheet cần định dạng.")?;
        let actual_id = sheet
            .pointer("/properties/sheetId")
            .and_then(Value::as_i64)
            .unwrap_or(0);
        if actual_id != expected_id {
            return Err("Tên sheet đã thay đổi. Hãy tải lại Google Sheet rồi thử lại.".into());
        }
        let plan = plan_catalog_format(sheet, options)?;
        let mut report = plan.report;
        if !apply {
            return Ok(report);
        }
        let unknown = |e: String| {
            if e.starts_with("NETWORK:") {
                format!("OUTCOME_UNKNOWN: Chưa xác định Google đã áp dụng định dạng hay chưa. Hãy tải lại Google Sheet để kiểm tra. ({e})")
            } else {
                e
            }
        };
        // Một lần ghi nguyên tử: chuỗi (stringValue) trước, rồi gộp, độ rộng cột, phông,
        // viền, TEXT, tự giãn hàng, cắt hàng/cột thừa. Lỗi thì Google không áp dụng gì.
        if !plan.requests.is_empty() {
            let endpoint = format!("{SHEETS_API_BASE}/{spreadsheet_id}:batchUpdate");
            let payload = json!({"requests": plan.requests});
            self.write_authed(self.http.post(&endpoint).json(&payload))
                .await
                .map_err(unknown)?;
        }
        report.applied = true;
        Ok(report)
    }

    /// Danh sách tên tab tối giản (gồm cả tab ẩn) để kiểm tra trùng tên nhanh.
    pub async fn tab_names(&self, spreadsheet_id: &str) -> Result<Vec<TabNameInfo>, String> {
        if parse_sheet_url(spreadsheet_id)?.spreadsheet_id != spreadsheet_id {
            return Err("Mã bảng tính không hợp lệ.".into());
        }
        let body = self.tab_names_metadata(spreadsheet_id).await?;
        Ok(map_tab_names(&body))
    }

    /// Tất cả tab (kể cả tab ẩn) theo thứ tự sheet, kèm màu tab.
    pub async fn print_tabs(&self, spreadsheet_id: &str) -> Result<(String, Vec<PrintTabInfo>), String> {
        if parse_sheet_url(spreadsheet_id)?.spreadsheet_id != spreadsheet_id {
            return Err("Mã bảng tính không hợp lệ.".into());
        }
        let mut endpoint = url::Url::parse(&format!("{SHEETS_API_BASE}/{spreadsheet_id}"))
            .map_err(|e| format!("Đường dẫn API không hợp lệ: {e}"))?;
        endpoint.query_pairs_mut().append_pair("fields", TAB_META_FIELDS);
        let endpoint_str = endpoint.to_string();
        let body = self.get_authed(&endpoint_str).await?;
        let name = body
            .pointer("/properties/title")
            .and_then(Value::as_str)
            .unwrap_or("Google Sheet")
            .to_string();
        Ok((name, map_print_tabs(&body)))
    }

    /// Xuất một tab ra PDF theo cấu hình in 2 mặt (thử lại tối đa 3 lần).
    pub async fn export_sheet_pdf(&self, spreadsheet_id: &str, sheet_id: &str) -> Result<Vec<u8>, String> {
        if parse_sheet_url(spreadsheet_id)?.spreadsheet_id != spreadsheet_id {
            return Err("Mã bảng tính không hợp lệ.".into());
        }
        let gid = sheet_id
            .parse::<i64>()
            .ok()
            .filter(|id| *id >= 0)
            .ok_or("Mã sheet không hợp lệ.")?;
        let mut url = url::Url::parse(&format!("{SHEETS_EXPORT_BASE}/{spreadsheet_id}/export"))
            .map_err(|e| format!("Đường dẫn xuất PDF không hợp lệ: {e}"))?;
        {
            let mut pairs = url.query_pairs_mut();
            for (key, value) in PDF_EXPORT_PARAMS {
                pairs.append_pair(key, value);
            }
            pairs.append_pair("gid", &gid.to_string());
        }
        let mut token = self.auth.valid_access_token(false).await?;
        let mut auth_retried = false;
        let mut last_error = String::new();
        let mut attempt = 0;
        while attempt < PDF_EXPORT_ATTEMPTS {
            attempt += 1;
            let mut retry_after_secs: Option<u64> = None;
            match self
                .http
                .get(url.clone())
                .bearer_auth(&token)
                .timeout(PDF_EXPORT_TIMEOUT)
                .send()
                .await
            {
                Err(e) => last_error = format!("không kết nối được Google ({e})"),
                Ok(resp) => {
                    let status = resp.status().as_u16();
                    if status == 401 && !auth_retried {
                        auth_retried = true;
                        attempt -= 1;
                        token = self.auth.valid_access_token(true).await?;
                        continue;
                    }
                    if matches!(status, 429 | 503) {
                        retry_after_secs = resp
                            .headers()
                            .get(reqwest::header::RETRY_AFTER)
                            .and_then(|v| v.to_str().ok())
                            .and_then(|s| s.trim().parse::<u64>().ok())
                            .map(|s| s.clamp(1, 15));
                    }
                    let content_type = resp
                        .headers()
                        .get(reqwest::header::CONTENT_TYPE)
                        .and_then(|v| v.to_str().ok())
                        .unwrap_or_default()
                        .to_ascii_lowercase();
                    if status == 200 && content_type.contains("pdf") {
                        let bytes = resp
                            .bytes()
                            .await
                            .map_err(|e| format!("Lỗi tải PDF từ Google ({e})."))?;
                        if bytes.starts_with(b"%PDF") {
                            return Ok(bytes.to_vec());
                        }
                        last_error = "Google không trả về PDF hợp lệ".into();
                    } else {
                        last_error = match status {
                            200 => "Google trả về trang đăng nhập thay vì PDF (hãy chia sẻ bảng tính cho email tài khoản dịch vụ)".into(),
                            401 | 403 => "tài khoản dịch vụ không có quyền xuất PDF bảng tính này".into(),
                            404 => "không tìm thấy bảng tính hoặc sheet".into(),
                            429 => "Google đang giới hạn tốc độ xuất PDF".into(),
                            code => format!("HTTP {code}"),
                        };
                        if matches!(status, 401 | 403 | 404) {
                            break;
                        }
                    }
                }
            }
            if attempt < PDF_EXPORT_ATTEMPTS {
                let wait_secs = retry_after_secs.unwrap_or_else(|| (2 * attempt).min(10));
                tokio::time::sleep(Duration::from_secs(wait_secs)).await;
            }
        }
        Err(format!("Không xuất được PDF: {last_error}."))
    }

    /// Xóa màu các tab đã xuất PDF nếu tab vẫn giữ đúng tên và màu lúc xuất.
    pub async fn clear_tab_colors(
        &self,
        spreadsheet_id: &str,
        items: &[TabColorExpectation],
    ) -> Result<TabColorResult, String> {
        if parse_sheet_url(spreadsheet_id)?.spreadsheet_id != spreadsheet_id {
            return Err("Mã bảng tính không hợp lệ.".into());
        }
        let mut endpoint = url::Url::parse(&format!("{SHEETS_API_BASE}/{spreadsheet_id}"))
            .map_err(|e| format!("Đường dẫn API không hợp lệ: {e}"))?;
        endpoint.query_pairs_mut().append_pair("fields", TAB_META_FIELDS);
        let endpoint_str = endpoint.to_string();
        let body = self.get_authed(&endpoint_str).await?;
        let (requests, result) = plan_clear_tab_colors(&body, items);
        if !requests.is_empty() {
            let endpoint = format!("{SHEETS_API_BASE}/{spreadsheet_id}:batchUpdate");
            let payload = json!({"requests": requests});
            self.write_authed(self.http.post(&endpoint).json(&payload))
                .await
                .map_err(|e| if e.starts_with("NETWORK:") {
                    format!("OUTCOME_UNKNOWN: Chưa xác định màu tab đã được đổi hay chưa. Hãy tải lại danh sách để kiểm tra. ({e})")
                } else { e })?;
        }
        Ok(result)
    }

    /// Đổi màu đồng loạt các tab đã chọn sang màu mới (hoặc bỏ màu nếu `target_color` rỗng).
    pub async fn batch_tab_colors(
        &self,
        spreadsheet_id: &str,
        items: &[TabColorExpectation],
        target_color: &str,
    ) -> Result<BatchTabColorResult, String> {
        if parse_sheet_url(spreadsheet_id)?.spreadsheet_id != spreadsheet_id {
            return Err("Mã bảng tính không hợp lệ.".into());
        }
        let mut endpoint = url::Url::parse(&format!("{SHEETS_API_BASE}/{spreadsheet_id}"))
            .map_err(|e| format!("Đường dẫn API không hợp lệ: {e}"))?;
        endpoint.query_pairs_mut().append_pair("fields", TAB_META_FIELDS);
        let endpoint_str = endpoint.to_string();
        let body = self.get_authed(&endpoint_str).await?;
        let (requests, result) = plan_batch_tab_colors(&body, items, target_color)?;
        if !requests.is_empty() {
            let endpoint = format!("{SHEETS_API_BASE}/{spreadsheet_id}:batchUpdate");
            let payload = json!({"requests": requests});
            self.write_authed(self.http.post(&endpoint).json(&payload))
                .await
                .map_err(|e| if e.starts_with("NETWORK:") {
                    format!("OUTCOME_UNKNOWN: Chưa xác định màu tab đã được đổi hay chưa. Hãy tải lại danh sách để kiểm tra. ({e})")
                } else { e })?;
        }
        Ok(result)
    }

    async fn fetch_sheet_with_fields(
        &self,
        spreadsheet_id: &str,
        sheet_id: &str,
        sheet_title: &str,
        fields: &str,
        include_comments: bool,
        limits: ReadLimits,
    ) -> Result<GSheetData, String> {
        let mut endpoint = url::Url::parse(&format!("{SHEETS_API_BASE}/{spreadsheet_id}"))
            .map_err(|e| format!("Đường dẫn API không hợp lệ: {e}"))?;
        {
            let mut pairs = endpoint.query_pairs_mut();
            pairs
                .append_pair("ranges", &quote_sheet_title(sheet_title))
                .append_pair("includeGridData", "true");
            if include_comments {
                pairs.append_pair("commentsViewMode", "COMMENTS_VIEW_MODE_INCLUDED");
            }
            pairs.append_pair("fields", fields);
        }
        let body = self.read_authed(self.http.get(endpoint), limits).await?;
        map_grid_sheet(&body, sheet_id)
    }

    pub async fn read_sheet(
        &self,
        spreadsheet_id: &str,
        sheet_id: &str,
        sheet_title: &str,
    ) -> Result<GSheetData, String> {
        self.fetch_sheet_with_fields(
            spreadsheet_id,
            sheet_id,
            sheet_title,
            &sheet_read_fields(),
            true,
            SHEET_READ,
        )
        .await
    }

    pub async fn fast_poll_sheet(
        &self,
        spreadsheet_id: &str,
        sheet_id: &str,
        sheet_title: &str,
    ) -> Result<GSheetData, String> {
        self.fetch_sheet_with_fields(
            spreadsheet_id,
            sheet_id,
            sheet_title,
            fast_poll_fields(),
            false,
            SHEET_POLL,
        )
        .await
    }

    pub async fn check_revision(&self, spreadsheet_id: &str) -> Result<Option<String>, String> {
        if parse_sheet_url(spreadsheet_id)?.spreadsheet_id != spreadsheet_id {
            return Err("Mã bảng tính không hợp lệ.".into());
        }
        if self.drive_unavailable.load(Ordering::Relaxed) {
            return Ok(None);
        }
        let mut endpoint = url::Url::parse(&format!("{DRIVE_API_BASE}/{spreadsheet_id}"))
            .map_err(|e| format!("Đường dẫn API không hợp lệ: {e}"))?;
        endpoint
            .query_pairs_mut()
            .append_pair("fields", "version,modifiedTime,headRevisionId")
            .append_pair("supportsAllDrives", "true");
        match self.read_authed(self.http.get(endpoint), DRIVE_PROBE).await {
            Ok(body) => {
                let version = body
                    .get("version")
                    .and_then(|v| {
                        v.as_i64()
                            .map(|n| n.to_string())
                            .or_else(|| v.as_str().map(ToOwned::to_owned))
                    })
                    .unwrap_or_default();
                let modified = body
                    .get("modifiedTime")
                    .and_then(Value::as_str)
                    .unwrap_or_default();
                let head_rev = body
                    .get("headRevisionId")
                    .and_then(Value::as_str)
                    .unwrap_or_default();
                if version.is_empty() && modified.is_empty() && head_rev.is_empty() {
                    Ok(None)
                } else {
                    Ok(Some(format!("{version}|{modified}|{head_rev}")))
                }
            }
            Err(err)
                if err.starts_with("PERMISSION:")
                    || err.starts_with("AUTH:")
                    || err.starts_with("Không tìm thấy Google Sheet") =>
            {
                self.drive_unavailable.store(true, Ordering::Relaxed);
                Ok(None)
            }
            Err(err) => Err(err),
        }
    }

    pub async fn poll_sheet(
        &self,
        spreadsheet_id: &str,
        sheet_title: &str,
    ) -> Result<HashMap<String, PollCell>, String> {
        let quoted = quote_sheet_title(sheet_title);
        let mut formula_url = url::Url::parse(&format!(
            "{SHEETS_API_BASE}/{spreadsheet_id}/values:batchGet"
        ))
        .map_err(|e| format!("Đường dẫn API không hợp lệ: {e}"))?;
        formula_url
            .query_pairs_mut()
            .append_pair("ranges", &quoted)
            .append_pair("valueRenderOption", "FORMULA");
        let formula_str = formula_url.to_string();

        let mut formatted_url = url::Url::parse(&format!(
            "{SHEETS_API_BASE}/{spreadsheet_id}/values:batchGet"
        ))
        .map_err(|e| format!("Đường dẫn API không hợp lệ: {e}"))?;
        formatted_url
            .query_pairs_mut()
            .append_pair("ranges", &quoted)
            .append_pair("valueRenderOption", "FORMATTED_VALUE");
        let formatted_str = formatted_url.to_string();

        let formula_body = self.get_authed(&formula_str).await?;
        let formatted_body = self.get_authed(&formatted_str).await?;

        let extract_rows = |body: &Value| -> Vec<Vec<Value>> {
            body.pointer("/valueRanges/0/values")
                .and_then(Value::as_array)
                .map(|rows| {
                    rows.iter()
                        .map(|r| r.as_array().cloned().unwrap_or_default())
                        .collect()
                })
                .unwrap_or_default()
        };

        let formulas = extract_rows(&formula_body);
        let formatted = extract_rows(&formatted_body);
        Ok(map_poll_values(&formulas, &formatted))
    }

    pub async fn update_cells(
        &self,
        spreadsheet_id: &str,
        sheet_title: &str,
        changes: &[CellUpdate],
    ) -> Result<HashMap<String, PollCell>, String> {
        if changes.is_empty() {
            return Ok(HashMap::new());
        }
        let endpoint_str = format!("{SHEETS_API_BASE}/{spreadsheet_id}/values:batchUpdate");
        let data: Vec<Value> = changes
            .iter()
            .map(|ch| {
                json!({
                    "range": a1_sheet_cell(sheet_title, ch.r, ch.c),
                    "values": [[ch.value]]
                })
            })
            .collect();
        let payload = json!({
            "valueInputOption": "USER_ENTERED",
            "includeValuesInResponse": true,
            "responseValueRenderOption": "FORMATTED_VALUE",
            "data": data
        });

        let body = self
            .write_authed(self.http.post(&endpoint_str).json(&payload))
            .await?;

        let responses = body
            .get("responses")
            .and_then(Value::as_array)
            .cloned()
            .unwrap_or_default();

        let mut updated = HashMap::with_capacity(changes.len());
        for (idx, ch) in changes.iter().enumerate() {
            let key = a1_cell(ch.r, ch.c);
            let formatted_text = responses
                .get(idx)
                .and_then(|r| r.pointer("/updatedData/values/0/0"))
                .and_then(|v| match v {
                    Value::String(s) => Some(s.clone()),
                    Value::Number(n) => Some(n.to_string()),
                    Value::Bool(b) => Some(if *b { "TRUE" } else { "FALSE" }.to_string()),
                    _ => None,
                })
                .unwrap_or_else(|| {
                    if let Some(stripped) = ch.value.strip_prefix('\'') {
                        stripped.to_string()
                    } else {
                        ch.value.clone()
                    }
                });
            let is_formula = ch.value.starts_with('=') && ch.value.len() > 1;
            let stored_raw = if let Some(stripped) = ch.value.strip_prefix('\'') {
                stripped.to_string()
            } else {
                ch.value.clone()
            };
            updated.insert(
                key,
                PollCell {
                    raw: stored_raw,
                    text: formatted_text,
                    formula: is_formula,
                },
            );
        }
        Ok(updated)
    }
}

#[cfg(test)]
mod sheet_action_tests {
    use super::*;

    fn metadata() -> Value {
        // Google may omit default zero values. Include a hidden tab between visible tabs.
        json!({"sheets": [
            {"properties": {}},
            {"properties": {"sheetId": 12, "index": 1, "hidden": true}},
            {"properties": {"sheetId": 22, "index": 2}},
            {"properties": {"sheetId": 33, "index": 3}}
        ]})
    }

    #[test]
    fn grid_read_fields_select_styles_and_dimensions_from_the_correct_objects() {
        let mask = sheet_read_fields();
        let mut path = Vec::new();
        let mut leaves = Vec::new();
        let mut start = 0;
        for (i, ch) in mask.char_indices() {
            if !matches!(ch, '(' | ')' | ',') { continue; }
            let name = &mask[start..i];
            if ch == '(' {
                assert!(!name.is_empty());
                path.push(name);
            } else {
                if !name.is_empty() {
                    leaves.push(format!("{}.{}", path.join("."), name));
                }
                if ch == ')' { path.pop().expect("unmatched closing parenthesis"); }
            }
            start = i + 1;
        }
        assert!(path.is_empty());
        assert_eq!(start, mask.len());
        for prefix in ["properties.defaultFormat", "sheets.data.rowData.values.effectiveFormat", "sheets.data.rowData.values.userEnteredFormat"] {
            for field in ["wrapStrategy", "backgroundColorStyle", "textFormat.foregroundColorStyle", "textFormat.fontSize", "textFormat.bold"] {
                assert!(leaves.contains(&format!("{prefix}.{field}")));
            }
        }
        for field in ["properties.spreadsheetTheme.themeColors.color", "properties.defaultFormat.borders",
            "sheets.data.rowData.values.effectiveFormat.borders", "sheets.merges",
            "sheets.data.columnMetadata.pixelSize", "sheets.data.rowMetadata.pixelSize", "sheets.data.rowData.values.userEnteredValue"] {
            assert!(leaves.iter().any(|leaf| leaf == field));
        }

        let fast_mask = fast_poll_fields();
        let mut fast_path = Vec::new();
        let mut fast_leaves = Vec::new();
        let mut fast_start = 0;
        for (i, ch) in fast_mask.char_indices() {
            if !matches!(ch, '(' | ')' | ',') { continue; }
            let name = &fast_mask[fast_start..i];
            if ch == '(' {
                assert!(!name.is_empty());
                fast_path.push(name);
            } else {
                if !name.is_empty() {
                    fast_leaves.push(format!("{}.{}", fast_path.join("."), name));
                }
                if ch == ')' { fast_path.pop().expect("unmatched closing parenthesis"); }
            }
            fast_start = i + 1;
        }
        assert!(fast_path.is_empty());
        assert_eq!(fast_start, fast_mask.len());
        for field in [
            "properties.spreadsheetTheme.themeColors.color",
            "sheets.merges",
            "sheets.data.rowData.values.userEnteredValue",
            "sheets.data.rowData.values.formattedValue",
            "sheets.data.rowData.values.note",
            "sheets.data.rowData.values.effectiveFormat.numberFormat.type",
        ] {
            assert!(fast_leaves.iter().any(|leaf| leaf == field));
        }
        assert!(!fast_leaves.iter().any(|leaf| leaf.contains("comments") ||
            (leaf.contains("effectiveFormat") && !leaf.ends_with("numberFormat.type"))));
    }

    #[test]
    fn move_translates_visible_positions_and_google_insertion_index() {
        let data = metadata();
        let forward = sheet_action_request(0, "move", &json!(2), &data, Some(33))
            .unwrap()
            .unwrap();
        assert_eq!(
            forward.pointer("/updateSheetProperties/properties/index"),
            Some(&json!(4))
        );
        let backward = sheet_action_request(33, "move", &json!(1), &data, Some(22))
            .unwrap()
            .unwrap();
        assert_eq!(
            backward.pointer("/updateSheetProperties/properties/index"),
            Some(&json!(2))
        );
        assert!(sheet_action_request(22, "move", &json!(1), &data, Some(22))
            .unwrap()
            .is_none());
        assert!(sheet_action_request(0, "move", &json!(3), &data, Some(33)).is_err());
        assert!(sheet_action_request(12, "move", &json!(0), &data, Some(0)).is_err());
        assert!(sheet_action_request(0, "move", &json!(1), &data, Some(33)).is_err());
    }

    #[test]
    fn action_requests_clone_rename_delete_and_color() {
        let data = metadata();
        assert_eq!(
            sheet_action_request(0, "rename", &json!("Hồ sơ"), &data, None)
                .unwrap()
                .unwrap(),
            json!({"updateSheetProperties": {"properties": {"sheetId": 0, "title": "Hồ sơ"}, "fields": "title"}})
        );
        assert_eq!(
            sheet_action_request(0, "clone", &json!("Bản sao"), &data, None)
                .unwrap()
                .unwrap(),
            json!({"duplicateSheet": {"sourceSheetId": 0, "insertSheetIndex": 1, "newSheetName": "Bản sao"}})
        );
        assert_eq!(
            sheet_action_request(22, "delete", &Value::Null, &data, None)
                .unwrap()
                .unwrap(),
            json!({"deleteSheet":{"sheetId":22}})
        );
        let colored = sheet_action_request(0, "color", &json!("#FF0080"), &data, None)
            .unwrap()
            .unwrap();
        assert_eq!(
            colored.pointer("/updateSheetProperties/properties/tabColorStyle/rgbColor/red"),
            Some(&json!(1.0))
        );
        assert_eq!(
            colored.pointer("/updateSheetProperties/properties/tabColorStyle/rgbColor/blue"),
            Some(&json!(128.0 / 255.0))
        );
        let cleared = sheet_action_request(0, "color", &json!(""), &data, None)
            .unwrap()
            .unwrap();
        assert_eq!(
            cleared.pointer("/updateSheetProperties/fields"),
            Some(&json!("tabColorStyle,tabColor"))
        );
        assert!(sheet_action_request(0, "color", &json!("#ééé"), &data, None).is_err());
        assert!(sheet_action_request(0, "rename", &json!(" "), &data, None).is_err());
        let only_one = json!({"sheets": [{"properties": {}}, {"properties": {"sheetId": 2, "index": 1, "hidden": true}}]});
        assert!(sheet_action_request(0, "delete", &Value::Null, &only_one, None).is_err());
    }

    #[test]
    fn pdf_export_params_use_requested_margins() {
        assert!(PDF_EXPORT_PARAMS.contains(&("top_margin", "0.3937")));
        assert!(PDF_EXPORT_PARAMS.contains(&("bottom_margin", "0.1969")));
        assert!(PDF_EXPORT_PARAMS.contains(&("left_margin", "0.3937")));
        assert!(PDF_EXPORT_PARAMS.contains(&("right_margin", "0.3937")));
    }
}
