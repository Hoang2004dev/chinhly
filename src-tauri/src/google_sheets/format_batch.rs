//! Chuẩn hóa nhiều tab trong một lượt: 1 yêu cầu đọc và 1 `batchUpdate` cho cả nhóm.
use super::catalog::{sheet_number, CatalogTab, MAX_TABS};
use super::{GoogleSheetsApi, SHEETS_API_BASE};
use crate::gsheet_catalog::{plan_catalog_format, CatalogFormatOptions, CatalogFormatReport};
use crate::gsheet_model::{parse_sheet_url, quote_sheet_title};
use serde::Serialize;
use serde_json::{json, Value};
use std::collections::{HashMap, HashSet};

/// Google khuyến nghị mỗi yêu cầu khoảng 2 MB. Vượt mức này thì giao diện chạy từng tab.
const MAX_PAYLOAD: usize = 2 * 1024 * 1024;

#[derive(Debug, Serialize)]
pub struct CatalogFormatItem {
    pub id: String,
    pub report: Option<CatalogFormatReport>,
    /// Lỗi riêng của tab này (ví dụ sai mẫu); các tab khác trong nhóm vẫn được xử lý.
    pub error: Option<String>,
}

fn plan_group(
    tabs: &[CatalogTab],
    body: &Value,
    options: &CatalogFormatOptions,
) -> (Vec<CatalogFormatItem>, Vec<Value>) {
    let by_id: HashMap<i64, &Value> = body["sheets"]
        .as_array()
        .map(Vec::as_slice)
        .unwrap_or_default()
        .iter()
        // Google có thể bỏ sheetId khi bằng 0.
        .map(|s| (s.pointer("/properties/sheetId").and_then(Value::as_i64).unwrap_or(0), s))
        .collect();
    let mut requests = Vec::new();
    let items = tabs
        .iter()
        .map(|tab| {
            let planned = tab
                .id
                .parse::<i64>()
                .ok()
                .and_then(|id| by_id.get(&id))
                .filter(|s| s.pointer("/properties/title").and_then(Value::as_str) == Some(tab.name.as_str()))
                .ok_or_else(|| "Tên sheet đã thay đổi. Hãy tải lại Google Sheet rồi thử lại.".to_string())
                .and_then(|sheet| plan_catalog_format(sheet, *options));
            let (report, error) = match planned {
                Ok(plan) => {
                    requests.extend(plan.requests);
                    (Some(plan.report), None)
                }
                Err(e) => (None, Some(e)),
            };
            CatalogFormatItem { id: tab.id.clone(), report, error }
        })
        .collect();
    (items, requests)
}

impl GoogleSheetsApi {
    /// `apply=false` chỉ kiểm tra. Khi ghi, cả nhóm nguyên tử: lỗi thì Google không áp dụng tab nào.
    pub async fn format_catalogs(
        &self,
        book: &str,
        tabs: &[CatalogTab],
        options: CatalogFormatOptions,
        apply: bool,
    ) -> Result<Vec<CatalogFormatItem>, String> {
        if parse_sheet_url(book)?.spreadsheet_id != book {
            return Err("Mã bảng tính không hợp lệ.".into());
        }
        if !(1..=MAX_TABS).contains(&tabs.len()) {
            return Err("Mỗi lượt chuẩn hóa cần từ 1 đến 20 tab.".into());
        }
        let mut seen = HashSet::new();
        for tab in tabs {
            if !seen.insert(sheet_number(&tab.id)?) {
                return Err("Danh sách tab bị trùng.".into());
            }
        }
        let mut endpoint = url::Url::parse(&format!("{SHEETS_API_BASE}/{book}"))
            .map_err(|e| format!("Đường dẫn API không hợp lệ: {e}"))?;
        {
            let mut query = endpoint.query_pairs_mut();
            for tab in tabs {
                query.append_pair("ranges", &quote_sheet_title(&tab.name));
            }
            query
                .append_pair("includeGridData", "true")
                .append_pair("fields", &options.read_fields());
        }
        let body = self.get_authed(endpoint.as_str()).await?;
        let (mut items, requests) = plan_group(tabs, &body, &options);
        if !apply {
            return Ok(items);
        }
        if !requests.is_empty() {
            let payload = json!({ "requests": requests });
            let size = serde_json::to_vec(&payload).map_err(|e| e.to_string())?.len();
            if size > MAX_PAYLOAD {
                return Err("BATCH_TOO_LARGE: Nhóm sheet quá lớn để ghi trong một lượt.".into());
            }
            let endpoint = format!("{SHEETS_API_BASE}/{book}:batchUpdate");
            self.write_authed(self.http.post(&endpoint).json(&payload)).await.map_err(|e| {
                if e.starts_with("NETWORK:") {
                    format!("OUTCOME_UNKNOWN: Chưa xác định Google đã áp dụng định dạng hay chưa. Hãy tải lại Google Sheet để kiểm tra. ({e})")
                } else {
                    e
                }
            })?;
        }
        for report in items.iter_mut().filter_map(|i| i.report.as_mut()) {
            report.applied = true;
        }
        Ok(items)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn sheet(id: i64, title: &str, a4: &str) -> Value {
        let row = |cells: &[&str]| {
            json!({"values": cells.iter().map(|s| json!({"userEnteredValue": {"stringValue": s}, "formattedValue": s})).collect::<Vec<_>>()})
        };
        let mut props = json!({"title": title, "gridProperties": {"rowCount": 50, "columnCount": 10}});
        if id != 0 {
            props["sheetId"] = json!(id);
        }
        json!({"properties": props, "data": [{"rowData": [
            row(&["MỤC LỤC"]), row(&[""]), row(&[""]),
            row(&[a4, "Số, ký hiệu văn bản", "Ngày tháng văn bản", "Tên loại và trích yếu nội dung văn bản", "Tác giả văn bản", "Tờ số/ Trang số", "Ghi chú"]),
            row(&["1", "01/QĐ", "01/02/2020", "Quyết định", "UBND", "1-2", ""])
        ]}]})
    }
    fn tab(id: &str, name: &str) -> CatalogTab {
        CatalogTab { id: id.into(), name: name.into(), detailed: false }
    }

    #[test]
    fn groups_valid_tabs_and_reports_bad_ones_separately() {
        // Google trả sheet theo thứ tự riêng; kết quả phải theo thứ tự tab yêu cầu.
        let body = json!({"sheets": [sheet(8, "3", "STT"), sheet(0, "1", "STT"), sheet(7, "2", "Khác"), sheet(9, "đã đổi", "STT")]});
        let tabs = [tab("0", "1"), tab("7", "2"), tab("8", "3"), tab("9", "4"), tab("10", "5")];
        let options = CatalogFormatOptions::default();
        let (items, requests) = plan_group(&tabs, &body, &options);
        assert_eq!(items.iter().map(|i| i.report.is_some()).collect::<Vec<_>>(), [true, false, true, false, false]);
        assert!(items[1].error.as_ref().unwrap().starts_with("NOT_CATALOG:"));
        assert!(items[3].error.as_ref().unwrap().contains("Tên sheet đã thay đổi"));
        let one = |s: Value| plan_catalog_format(&s, options).unwrap().requests;
        let expected: Vec<_> = one(sheet(0, "1", "STT")).into_iter().chain(one(sheet(8, "3", "STT"))).collect();
        assert_eq!(requests, expected);
    }
}
