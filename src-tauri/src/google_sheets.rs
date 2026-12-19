use crate::{
    google_auth::{GoogleAuthManager, DRIVE_READONLY_SCOPE},
    gsheet_grid::GridOperation,
    gsheet_model::{
        a1_cell, a1_sheet_cell, map_grid_sheet, map_poll_values, map_spreadsheet_info,
        parse_sheet_url, quote_sheet_title, CellUpdate, GSheetData, GSheetInfo, PollCell,
    },
};
use serde::Serialize;
use serde_json::{json, Value};
use std::{collections::HashMap, io::Cursor, sync::Arc, time::Duration};

const SHEETS_API_BASE: &str = "https://sheets.googleapis.com/v4/spreadsheets";
const STYLE_FIELDS: &str = "horizontalAlignment,verticalAlignment,wrapStrategy,backgroundColor,backgroundColorStyle,textFormat(fontFamily,fontSize,bold,italic,underline,foregroundColor,foregroundColorStyle)";

fn sheet_read_fields() -> String {
    format!(
        "properties(defaultFormat({STYLE_FIELDS},borders),spreadsheetTheme(primaryFontFamily,themeColors(colorType,color))),\
         sheets(properties(sheetId,title,tabColorStyle,tabColor,gridProperties),merges,\
         protectedRanges(range,warningOnly,requestingUserCanEdit,unprotectedRanges),\
         data(startRow,startColumn,columnMetadata(pixelSize,hiddenByUser,hiddenByFilter),\
         rowMetadata(pixelSize,hiddenByUser,hiddenByFilter),rowData(values(userEnteredValue,formattedValue,\
         effectiveFormat({STYLE_FIELDS},borders),userEnteredFormat({STYLE_FIELDS})))))"
    )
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

pub struct GoogleSheetsApi {
    auth: Arc<GoogleAuthManager>,
    http: reqwest::Client,
}

impl GoogleSheetsApi {
    pub fn new(auth: Arc<GoogleAuthManager>) -> Self {
        let http = reqwest::Client::builder()
            .timeout(Duration::from_secs(60))
            .build()
            .expect("Không khởi tạo được Google Sheets HTTP client");
        Self { auth, http }
    }

    async fn send_authed<F>(&self, build_req: F) -> Result<Value, String>
    where
        F: Fn(&reqwest::Client, &str) -> reqwest::RequestBuilder,
    {
        let mut token = self.auth.valid_access_token(false).await?;
        for attempt in 0..2 {
            let resp = build_req(&self.http, &token)
                .send()
                .await
                .map_err(|e| format!("NETWORK: Không kết nối được tới Google Sheets ({e})."))?;

            let status = resp.status();
            if status.as_u16() == 401 && attempt == 0 {
                token = self.auth.valid_access_token(true).await?;
                continue;
            }

            let bytes = resp
                .bytes()
                .await
                .map_err(|e| format!("NETWORK: Lỗi đọc phản hồi Google Sheets ({e})."))?;
            let json_val: Value = serde_json::from_slice(&bytes).unwrap_or(Value::Null);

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
                429 => "RATE_LIMIT: Google Sheets đang giới hạn tốc độ (HTTP 429).".into(),
                code if code >= 500 => format!("NETWORK: Máy chủ Google Sheets tạm thời gặp lỗi ({code})."),
                code => format!(
                    "Lỗi Google Sheets ({code}){}",
                    if api_msg.is_empty() { String::new() } else { format!(": {api_msg}") }
                ),
            });
        }
        Err(
            "AUTH: Không xác thực được tài khoản dịch vụ Google. Hãy kiểm tra khóa và cấu hình."
                .into(),
        )
    }

    async fn read_authed<F>(&self, build_req: F) -> Result<Value, String>
    where
        F: Fn(&reqwest::Client, &str) -> reqwest::RequestBuilder,
    {
        let delays = [1, 2, 4];
        for delay in delays {
            match self.send_authed(&build_req).await {
                Err(error) if error.starts_with("NETWORK:") || error.starts_with("RATE_LIMIT:") => {
                    let jitter = std::time::SystemTime::now()
                        .duration_since(std::time::UNIX_EPOCH)
                        .unwrap_or_default().subsec_millis() as u64;
                    tokio::time::sleep(Duration::from_millis(delay * 1000 + jitter)).await;
                }
                result => return result,
            }
        }
        self.send_authed(build_req).await
    }

    pub async fn open(&self, url: &str) -> Result<GSheetInfo, String> {
        let parsed = parse_sheet_url(url)?;
        let mut endpoint = url::Url::parse(&format!("{SHEETS_API_BASE}/{}", parsed.spreadsheet_id))
            .map_err(|e| format!("Đường dẫn API không hợp lệ: {e}"))?;
        endpoint.query_pairs_mut().append_pair(
            "fields",
            "spreadsheetId,properties(title,spreadsheetTheme(themeColors(colorType,color))),sheets(properties(sheetId,title,index,hidden,tabColorStyle,tabColor,gridProperties))",
        );
        let endpoint_str = endpoint.to_string();
        let body = self
            .send_authed(|client, token| client.get(&endpoint_str).bearer_auth(token))
            .await?;
        map_spreadsheet_info(&body, parsed.gid)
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
        let metadata = self
            .send_authed(|client, token| client.get(&metadata_url).bearer_auth(token))
            .await?;
        let Some(request) =
            sheet_action_request(sheet_id, action, value, &metadata, expected_target_id)?
        else {
            return Ok(SheetActionResult { new_sheet_id: None });
        };
        let endpoint = format!("{SHEETS_API_BASE}/{spreadsheet_id}:batchUpdate");
        let payload = json!({"requests": [request]});
        let body = self.send_authed(|client, token| client.post(&endpoint).bearer_auth(token).json(&payload)).await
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
        self.send_authed(|client, token| client.post(&endpoint).bearer_auth(token).json(&body))
            .await
            .map_err(|e| if e.starts_with("NETWORK:") {
                format!("OUTCOME_UNKNOWN: Hãy tải lại Google Sheet để kiểm tra thao tác đã được áp dụng hay chưa. ({e})")
            } else { e })?;
        Ok(())
    }

    pub async fn read_sheet(
        &self,
        spreadsheet_id: &str,
        sheet_id: &str,
        sheet_title: &str,
    ) -> Result<GSheetData, String> {
        let mut endpoint = url::Url::parse(&format!("{SHEETS_API_BASE}/{spreadsheet_id}"))
            .map_err(|e| format!("Đường dẫn API không hợp lệ: {e}"))?;
        endpoint
            .query_pairs_mut()
            .append_pair("ranges", &quote_sheet_title(sheet_title))
            .append_pair("includeGridData", "true")
            .append_pair("fields", &sheet_read_fields());
        let endpoint_str = endpoint.to_string();
        let body = self
            .read_authed(|client, token| client.get(&endpoint_str).bearer_auth(token))
            .await?;
        map_grid_sheet(&body, sheet_id)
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

        let formula_body = self
            .send_authed(|client, token| client.get(&formula_str).bearer_auth(token))
            .await?;
        let formatted_body = self
            .send_authed(|client, token| client.get(&formatted_str).bearer_auth(token))
            .await?;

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
            .send_authed(|client, token| {
                client.post(&endpoint_str).bearer_auth(token).json(&payload)
            })
            .await?;

        let responses = body
            .get("responses")
            .and_then(Value::as_array);

        let mut updated = HashMap::with_capacity(changes.len());
        for (idx, ch) in changes.iter().enumerate() {
            let key = a1_cell(ch.r, ch.c);
            let formatted_text = responses
                .and_then(|items| items.get(idx))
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

    fn check_spreadsheet_id(spreadsheet_id: &str) -> Result<(), String> {
        if parse_sheet_url(spreadsheet_id)?.spreadsheet_id != spreadsheet_id {
            return Err("Mã bảng tính không hợp lệ.".into());
        }
        Ok(())
    }

    async fn check_drive_can_edit(&self, spreadsheet_id: &str) -> Option<bool> {
        let token = self
            .auth
            .valid_access_token_for_scope(DRIVE_READONLY_SCOPE, false)
            .await
            .ok()?;
        let mut endpoint =
            url::Url::parse(&format!("https://www.googleapis.com/drive/v3/files/{spreadsheet_id}"))
                .ok()?;
        endpoint
            .query_pairs_mut()
            .append_pair("fields", "capabilities(canEdit)");
        let resp = self
            .http
            .get(endpoint.as_str())
            .bearer_auth(token)
            .send()
            .await
            .ok()?;
        if !resp.status().is_success() {
            return None;
        }
        let body: Value = resp.json().await.ok()?;
        body.pointer("/capabilities/canEdit").and_then(Value::as_bool)
    }

    pub async fn manager_metadata(&self, spreadsheet_id: &str, include_merges: bool) -> Result<Value, String> {
        Self::check_spreadsheet_id(spreadsheet_id)?;
        let mut endpoint = url::Url::parse(&format!("{SHEETS_API_BASE}/{spreadsheet_id}"))
            .map_err(|e| format!("Đường dẫn API không hợp lệ: {e}"))?;
        let merges = if include_merges { ",merges" } else { "" };
        let fields = format!("spreadsheetId,properties(title,locale),sheets(properties(sheetId,title,index,sheetType,hidden,tabColorStyle,tabColor,gridProperties(rowCount,columnCount)){merges})");
        endpoint.query_pairs_mut().append_pair("fields", &fields);
        let endpoint_str = endpoint.to_string();
        let mut body = self
            .read_authed(|client, token| client.get(&endpoint_str).bearer_auth(token))
            .await?;
        let can_edit = self.check_drive_can_edit(spreadsheet_id).await.unwrap_or(true);
        if let Some(obj) = body.as_object_mut() {
            obj.insert("canEdit".to_string(), Value::Bool(can_edit));
        }
        Ok(body)
    }

    pub async fn manager_values_get(
        &self,
        spreadsheet_id: &str,
        ranges: &[String],
        render: &str,
    ) -> Result<Value, String> {
        Self::check_spreadsheet_id(spreadsheet_id)?;
        if ranges.is_empty() {
            return Ok(json!({ "valueRanges": [] }));
        }
        let mut endpoint =
            url::Url::parse(&format!("{SHEETS_API_BASE}/{spreadsheet_id}/values:batchGet"))
                .map_err(|e| format!("Đường dẫn API không hợp lệ: {e}"))?;
        {
            let mut pairs = endpoint.query_pairs_mut();
            for r in ranges {
                pairs.append_pair("ranges", r);
            }
            pairs.append_pair("valueRenderOption", render);
        }
        let endpoint_str = endpoint.to_string();
        self.read_authed(|client, token| client.get(&endpoint_str).bearer_auth(token))
            .await
    }

    pub async fn manager_values_filter(
        &self,
        spreadsheet_id: &str,
        filters: &[Value],
        major_dimension: &str,
        render: &str,
    ) -> Result<Value, String> {
        Self::check_spreadsheet_id(spreadsheet_id)?;
        if filters.is_empty() {
            return Ok(json!({ "valueRanges": [] }));
        }
        let mut endpoint = url::Url::parse(&format!(
            "{SHEETS_API_BASE}/{spreadsheet_id}/values:batchGetByDataFilter"
        ))
        .map_err(|e| format!("Đường dẫn API không hợp lệ: {e}"))?;
        endpoint
            .query_pairs_mut()
            .append_pair("fields", "valueRanges(dataFilters(gridRange),valueRange(values))");
        let endpoint_str = endpoint.to_string();
        let payload = json!({
            "dataFilters": filters,
            "majorDimension": major_dimension,
            "valueRenderOption": render,
        });
        self.send_authed(|client, token| client.post(&endpoint_str).bearer_auth(token).json(&payload))
            .await
    }

    pub async fn manager_grid_get(
        &self,
        spreadsheet_id: &str,
        ranges: &[String],
        fields: &str,
    ) -> Result<Value, String> {
        Self::check_spreadsheet_id(spreadsheet_id)?;
        if ranges.is_empty() {
            return Ok(json!({ "sheets": [] }));
        }
        let mut endpoint = url::Url::parse(&format!("{SHEETS_API_BASE}/{spreadsheet_id}"))
            .map_err(|e| format!("Đường dẫn API không hợp lệ: {e}"))?;
        {
            let mut pairs = endpoint.query_pairs_mut();
            for r in ranges {
                pairs.append_pair("ranges", r);
            }
            pairs.append_pair("includeGridData", "true");
            pairs.append_pair("fields", fields);
        }
        let endpoint_str = endpoint.to_string();
        self.send_authed(|client, token| client.get(&endpoint_str).bearer_auth(token))
            .await
    }

    pub async fn manager_batch_update(
        &self,
        spreadsheet_id: &str,
        requests: &[Value],
    ) -> Result<Value, String> {
        Self::check_spreadsheet_id(spreadsheet_id)?;
        if requests.is_empty() {
            return Ok(json!({ "replies": [] }));
        }
        let endpoint_str = format!("{SHEETS_API_BASE}/{spreadsheet_id}:batchUpdate");
        let payload = json!({
            "requests": requests,
            "includeSpreadsheetInResponse": false,
        });
        self.send_authed(|client, token| {
            client
                .post(&endpoint_str)
                .bearer_auth(token)
                .timeout(Duration::from_secs(120))
                .json(&payload)
        })
        .await
        .map_err(|e| {
            if e.starts_with("NETWORK:") {
                format!("OUTCOME_UNKNOWN: Không xác nhận được ghi API; kiểm tra Google Sheets trước khi chạy lại. ({e})")
            } else {
                e
            }
        })
    }

    pub async fn manager_export_xlsx(&self, spreadsheet_id: &str) -> Result<Vec<u8>, String> {
        Self::check_spreadsheet_id(spreadsheet_id)?;
        let token = self
            .auth
            .valid_access_token_for_scope(DRIVE_READONLY_SCOPE, false)
            .await?;
        let drive_url = format!(
            "https://www.googleapis.com/drive/v3/files/{spreadsheet_id}/export?mimeType=application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        );
        let docs_url = format!("https://docs.google.com/spreadsheets/d/{spreadsheet_id}/export?format=xlsx");
        let mut last_err = String::new();
        for url in [drive_url, docs_url] {
            let resp = self
                .http
                .get(&url)
                .bearer_auth(&token)
                .timeout(Duration::from_secs(120))
                .send()
                .await
                .map_err(|e| format!("NETWORK: Không tải được bản sao XLSX ({e})."))?;
            if resp.status().is_success() {
                let bytes = resp
                    .bytes()
                    .await
                    .map_err(|e| format!("NETWORK: Lỗi đọc dữ liệu XLSX ({e})."))?
                    .to_vec();
                let mut archive = zip::ZipArchive::new(Cursor::new(&bytes))
                    .map_err(|_| "Tệp sao lưu XLSX tải về không hợp lệ.".to_string())?;
                if archive.by_name("xl/workbook.xml").is_err() {
                    return Err("Tệp sao lưu XLSX thiếu xl/workbook.xml.".into());
                }
                return Ok(bytes);
            }
            let status = resp.status().as_u16();
            let msg = resp.text().await.unwrap_or_default();
            last_err = format!("Không tải được bản sao XLSX (HTTP {status}): {msg}");
        }
        Err(last_err)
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
}
