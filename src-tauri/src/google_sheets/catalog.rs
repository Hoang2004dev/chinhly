//! Common bounded A5:H snapshots and checked batch writes for catalog tools.
use super::{GoogleSheetsApi, SHEETS_API_BASE, SHEET_READ};
use crate::gsheet_model::{parse_sheet_url, GSheetMerge, MAX_ROWS};
use serde::Deserialize;
use serde_json::{json, Value};
use sha2::{Digest, Sha256};
use std::collections::{HashMap, HashSet};

pub(super) const FIRST_ROW: u32 = 5;
pub(super) const MAX_TABS: usize = 20;
pub(super) const MAX_READ_TABS: usize = 40;
pub(super) const MAX_CHANGES: usize = 50_000;

#[derive(Deserialize)]
pub struct CatalogTab {
    pub(super) id: String,
    pub(super) name: String,
    #[serde(default)]
    pub(super) detailed: bool,
}

impl CatalogTab {
    fn first_row(&self) -> u32 {
        if self.detailed { 3 } else { FIRST_ROW }
    }
}

pub(super) fn sheet_number(id: &str) -> Result<i32, String> {
    id.parse::<i32>()
        .ok()
        .filter(|n| *n >= 0 && n.to_string() == id)
        .ok_or_else(|| "Mã tab không hợp lệ.".to_string())
}

pub(super) fn read_filters(tabs: &[CatalogTab]) -> Result<Value, String> {
    if !(1..=MAX_READ_TABS).contains(&tabs.len()) {
        return Err("Mỗi lượt đọc cần từ 1 đến 40 tab.".into());
    }
    let mut seen = HashSet::new();
    let mut filters = Vec::with_capacity(tabs.len());
    for tab in tabs {
        let id = sheet_number(&tab.id)?;
        if !seen.insert(id) || !tab.name.starts_with(|c: char| c.is_ascii_digit()) {
            return Err("Tab bị trùng hoặc tên tab không bắt đầu bằng số.".into());
        }
        filters.push(json!({"gridRange": {
            "sheetId": id, "startRowIndex": tab.first_row() - 1, "endRowIndex": MAX_ROWS,
            "startColumnIndex": 0, "endColumnIndex": 8
        }}));
    }
    Ok(json!({"dataFilters": filters}))
}

pub(super) fn array<'a>(node: &'a Value, field: &str) -> &'a [Value] {
    node[field]
        .as_array()
        .map(Vec::as_slice)
        .unwrap_or_default()
}

// Google grid ranges use zero-based starts and exclusive ends. Omitted endpoints
// mean the edge of the sheet, including ranges that protect an entire worksheet.
fn bounds(range: &Value) -> GSheetMerge {
    let n = |key: &str, fallback| {
        range[key]
            .as_u64()
            .and_then(|v| u32::try_from(v).ok())
            .unwrap_or(fallback)
    };
    GSheetMerge {
        r1: n("startRowIndex", 0).saturating_add(1),
        r2: n("endRowIndex", u32::MAX),
        c1: n("startColumnIndex", 0).saturating_add(1),
        c2: n("endColumnIndex", u32::MAX),
    }
}

// Clip a protection to one requested column and subtract unprotected ranges.
// Warning-only ranges and ranges owned by the service account still count.
pub(super) fn locked_intervals(protection: &Value, col: u32, last: u32) -> Vec<(u32, u32)> {
    let range = bounds(&protection["range"]);
    let mut from = range.r1.max(FIRST_ROW);
    let through = range.r2.min(last);
    if col < range.c1 || col > range.c2 || from > through {
        return Vec::new();
    }
    let mut exceptions: Vec<_> = array(protection, "unprotectedRanges")
        .iter()
        .map(bounds)
        .filter(|r| r.c1 <= col && r.c2 >= col && r.r1 <= through && r.r2 >= from)
        .collect();
    exceptions.sort_by_key(|r| r.r1);
    let mut intervals = Vec::new();
    for exception in exceptions {
        if exception.r1 > from {
            intervals.push((from, exception.r1 - 1));
        }
        from = from.max(exception.r2.saturating_add(1));
    }
    if from <= through {
        intervals.push((from, through));
    }
    intervals
}

pub(super) struct CatalogGrid<'a> {
    pub(super) headers: &'a [Value],
    pub(super) data: &'a [Value],
    pub(super) max_col: u32,
    pub(super) merges: Vec<GSheetMerge>,
    pub(super) protected_ranges: &'a [Value],
    pub(super) truncated: bool,
    pub(super) digest: Sha256,
}

fn catalog_grid<'a>(tab: &CatalogTab, sheet: &'a mut Value) -> Result<CatalogGrid<'a>, String> {
    // serde_json uses BTreeMap (no preserve_order), so object keys are already canonically sorted.
    let props = &sheet["properties"];
    if props["title"].as_str() != Some(tab.name.as_str())
        || props["hidden"] == true
        || props["sheetType"]
            .as_str()
            .is_some_and(|kind| kind != "GRID")
    {
        return Err(format!(
            "Tab “{}” đã đổi tên, bị ẩn hoặc không còn là bảng dữ liệu.",
            tab.name
        ));
    }
    let rows = props["gridProperties"]["rowCount"]
        .as_u64()
        .ok_or("Thiếu kích thước tab.")?;
    let merges = array(sheet, "merges").iter().map(bounds).collect();
    let max_col = props["gridProperties"]["columnCount"]
        .as_u64()
        .and_then(|n| u32::try_from(n).ok())
        .ok_or("Thiếu số cột của tab.")?;
    let mut digest = Sha256::new();
    serde_json::to_writer(
        &mut digest,
        &(props, &sheet["merges"], &sheet["protectedRanges"]),
    )
    .map_err(|e| e.to_string())?;
    // Exactly one filter per unique tab, so there is at most one grid block.
    let data = match array(sheet, "data") {
        [] => &[][..],
        [grid] => {
            let data = array(grid, "rowData");
            if !data.is_empty()
                && (grid["startRow"].as_u64() != Some(u64::from(tab.first_row() - 1))
                    || grid["startColumn"].as_u64().unwrap_or(0) != 0
                    || data.len() > (MAX_ROWS - tab.first_row() + 1) as usize)
            {
                return Err("Google trả về vùng đọc không đúng yêu cầu.".into());
            }
            data
        }
        _ => return Err("Google trả về nhiều vùng cho một tab.".into()),
    };
    // Keep record offsets relative to A5 even when the audit requests A3 and H4.
    let (headers, data) = data.split_at(data.len().min((FIRST_ROW - tab.first_row()) as usize));
    Ok(CatalogGrid {
        headers,
        data,
        max_col,
        merges,
        protected_ranges: array(sheet, "protectedRanges"),
        truncated: rows > u64::from(MAX_ROWS),
        digest,
    })
}

pub(super) fn map_sheets<T>(
    book: &str,
    tabs: &[CatalogTab],
    response: &mut Value,
    compact: fn(&CatalogTab, CatalogGrid) -> Result<T, String>,
) -> Result<Vec<T>, String> {
    if response["spreadsheetId"].as_str() != Some(book) {
        return Err("Google trả về bảng tính không đúng yêu cầu.".into());
    }
    let sheets = response["sheets"]
        .as_array_mut()
        .ok_or("Thiếu dữ liệu tab.")?;
    let mut by_id = HashMap::new();
    for sheet in sheets {
        // Default sheetId=0 can be omitted by the API.
        let id = sheet
            .pointer("/properties/sheetId")
            .map(|v| v.as_u64().ok_or("Mã tab không hợp lệ."))
            .transpose()?
            .unwrap_or(0)
            .to_string();
        if by_id.insert(id, sheet).is_some() {
            return Err("Google trả về mã tab trùng.".into());
        }
    }
    tabs.iter()
        .map(|tab| {
            let sheet = by_id
                .remove(&tab.id)
                .ok_or_else(|| format!("Không tìm thấy tab “{}”.", tab.name))?;
            compact(tab, catalog_grid(tab, sheet)?)
        })
        .collect()
}

impl GoogleSheetsApi {
    pub(super) async fn read_catalog<T>(
        &self,
        book: &str,
        tabs: &[CatalogTab],
        fields: &str,
        compact: fn(&CatalogTab, CatalogGrid) -> Result<T, String>,
    ) -> Result<Vec<T>, String> {
        if parse_sheet_url(book)?.spreadsheet_id != book {
            return Err("Mã bảng tính không hợp lệ.".into());
        }
        let payload = read_filters(tabs)?;
        let endpoint = format!("{SHEETS_API_BASE}/{book}:getByDataFilter");
        let request = self
            .http
            .post(endpoint)
            .query(&[("fields", fields)])
            .json(&payload);
        let mut response = self.read_authed(request, SHEET_READ).await?;
        map_sheets(book, tabs, &mut response, compact)
    }
    pub(super) async fn write_catalog(
        &self,
        book: &str,
        requests: Vec<Value>,
    ) -> Result<(), String> {
        if parse_sheet_url(book)?.spreadsheet_id != book {
            return Err("Mã bảng tính không hợp lệ.".into());
        }
        let count = requests.len();
        let mut payload = json!({});
        payload["requests"] = Value::Array(requests);
        let endpoint = format!("{SHEETS_API_BASE}/{book}:batchUpdate");
        let result = self.write_authed(self.http.post(&endpoint).json(&payload)).await
            .map_err(|e| if e.starts_with("NETWORK:") {
                format!("OUTCOME_UNKNOWN: Chưa xác định kết quả ghi. Hãy đọc lại trước khi thử lại. ({e})")
            } else { e })?;
        if result["spreadsheetId"].as_str() != Some(book)
            || array(&result, "replies").len() != count
        {
            return Err(
                "OUTCOME_UNKNOWN: Google chưa xác nhận đủ các vùng đã ghi. Hãy đọc lại dữ liệu."
                    .into(),
            );
        }
        Ok(())
    }
}
