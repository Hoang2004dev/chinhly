use crate::{
    google_auth::GoogleAuthManager,
    gsheet_model::{
        a1_cell, a1_sheet_cell, map_grid_sheet, map_poll_values, map_spreadsheet_info,
        parse_sheet_url, quote_sheet_title, CellUpdate, GSheetData, GSheetInfo, PollCell,
    },
};
use serde_json::{json, Value};
use std::{collections::HashMap, sync::Arc, time::Duration};

const SHEETS_API_BASE: &str = "https://sheets.googleapis.com/v4/spreadsheets";

pub struct GoogleSheetsApi {
    auth: Arc<GoogleAuthManager>,
    http: reqwest::Client,
}

impl GoogleSheetsApi {
    pub fn new(auth: Arc<GoogleAuthManager>) -> Self {
        let http = reqwest::Client::builder()
            .timeout(Duration::from_secs(20))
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

            let text = resp
                .text()
                .await
                .map_err(|e| format!("NETWORK: Lỗi đọc phản hồi Google Sheets ({e})."))?;
            let json_val: Value = serde_json::from_str(&text).unwrap_or(Value::Null);

            if status.is_success() {
                return Ok(json_val);
            }

            let api_msg = json_val
                .pointer("/error/message")
                .and_then(Value::as_str)
                .unwrap_or("");
            return Err(match status.as_u16() {
                401 => "AUTH: Phiên đăng nhập Google đã hết hạn. Hãy đăng nhập lại.".into(),
                403 => format!(
                    "PERMISSION: Tài khoản không có quyền truy cập hoặc sửa ô này trên Google Sheet.{}",
                    if api_msg.is_empty() { String::new() } else { format!(" ({api_msg})") }
                ),
                400 => format!(
                    "PERMISSION: Dữ liệu hoặc vùng ô không hợp lệ / đang bị bảo vệ.{}",
                    if api_msg.is_empty() { String::new() } else { format!(" ({api_msg})") }
                ),
                404 => "Không tìm thấy Google Sheet. Kiểm tra lại đường link hoặc quyền chia sẻ.".into(),
                429 => "NETWORK: Đang vượt giới hạn tốc độ tạm thời của Google Sheets. Thử lại sau vài giây.".into(),
                code if code >= 500 => format!("NETWORK: Máy chủ Google Sheets tạm thời gặp lỗi ({code})."),
                code => format!(
                    "Lỗi Google Sheets ({code}){}",
                    if api_msg.is_empty() { String::new() } else { format!(": {api_msg}") }
                ),
            });
        }
        Err("AUTH: Phiên đăng nhập Google đã hết hạn. Hãy đăng nhập lại.".into())
    }

    pub async fn open(&self, url: &str) -> Result<GSheetInfo, String> {
        let parsed = parse_sheet_url(url)?;
        let mut endpoint = url::Url::parse(&format!("{SHEETS_API_BASE}/{}", parsed.spreadsheet_id))
            .map_err(|e| format!("Đường dẫn API không hợp lệ: {e}"))?;
        endpoint.query_pairs_mut().append_pair(
            "fields",
            "spreadsheetId,properties.title,sheets(properties(sheetId,title,index,hidden,tabColorStyle,tabColor,gridProperties))",
        );
        let endpoint_str = endpoint.to_string();
        let body = self
            .send_authed(|client, token| client.get(&endpoint_str).bearer_auth(token))
            .await?;
        map_spreadsheet_info(&body, parsed.gid)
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
            .append_pair(
                "fields",
                "sheets(properties(sheetId,title,tabColorStyle,tabColor,gridProperties),merges,protectedRanges(range,warningOnly,requestingUserCanEdit,unprotectedRanges),data(startRow,startColumn,columnMetadata(pixelSize,hiddenByUser,hiddenByFilter),rowMetadata(pixelSize,hiddenByUser,hiddenByFilter),rowData(values(userEnteredValue,formattedValue,effectiveFormat(horizontalAlignment,verticalAlignment,wrapStrategy,backgroundColor,backgroundColorStyle,textFormat(fontFamily,fontSize,bold,italic,underline,foregroundColor,foregroundColorStyle))))))",
            );
        let endpoint_str = endpoint.to_string();
        let body = self
            .send_authed(|client, token| client.get(&endpoint_str).bearer_auth(token))
            .await?;
        map_grid_sheet(&body, sheet_id)
    }

    pub async fn poll_sheet(
        &self,
        spreadsheet_id: &str,
        sheet_title: &str,
    ) -> Result<HashMap<String, PollCell>, String> {
        let quoted = quote_sheet_title(sheet_title);
        let mut formula_url =
            url::Url::parse(&format!("{SHEETS_API_BASE}/{spreadsheet_id}/values:batchGet"))
                .map_err(|e| format!("Đường dẫn API không hợp lệ: {e}"))?;
        formula_url
            .query_pairs_mut()
            .append_pair("ranges", &quoted)
            .append_pair("valueRenderOption", "FORMULA");
        let formula_str = formula_url.to_string();

        let mut formatted_url =
            url::Url::parse(&format!("{SHEETS_API_BASE}/{spreadsheet_id}/values:batchGet"))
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
