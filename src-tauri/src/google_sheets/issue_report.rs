//! Create a new, self-contained Google Sheets report from an issue scan.
use super::{GoogleSheetsApi, SHEETS_API_BASE};
use crate::gsheet_model::{map_spreadsheet_info, parse_sheet_url, quote_sheet_title, GSheetInfo};
use serde::{Deserialize, Serialize};
use serde_json::{json, Value};
use std::collections::HashSet;
use uuid::Uuid;

const HEADERS: [&str; 7] = [
    "STT",
    "Tab",
    "Ô",
    "Cột kiểm tra",
    "Giá trị khi quét",
    "Lý do",
    "Ghi chú",
];

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
pub struct IssueReport {
    title: String,
    summary: String,
    rows: Vec<Issue>,
}

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct Issue {
    tab: String,
    address: String,
    column: String,
    value: String,
    reason: String,
    note: String,
}

#[derive(Serialize)]
pub struct IssueReportResult {
    id: String,
    name: String,
    info: GSheetInfo,
}

impl IssueReport {
    fn cells<'a>(&'a self, index: usize, ordinal: &'a str) -> [&'a str; 7] {
        match index {
            0 => [&self.summary, "", "", "", "", "", ""],
            1 => HEADERS,
            _ => {
                let row = &self.rows[index - 2];
                [
                    ordinal,
                    &row.tab,
                    &row.address,
                    &row.column,
                    &row.value,
                    &row.reason,
                    &row.note,
                ]
            }
        }
    }
}

fn report_target(book: &str, data: &Value, title: &str) -> Result<(i32, String), String> {
    const PATTERN: &[u8] = b"0000-00-00 00-00-00";
    let stamp = title.strip_prefix("Report ").unwrap_or_default();
    if stamp.len() != PATTERN.len()
        || !stamp.bytes().zip(PATTERN).all(|(b, &p)| {
            if p == b'0' {
                b.is_ascii_digit()
            } else {
                b == p
            }
        })
    {
        return Err("Tên báo cáo cần có dạng Report YYYY-MM-DD HH-mm-ss.".into());
    }
    if data["spreadsheetId"].as_str() != Some(book) {
        return Err("Google trả về bảng tính không đúng yêu cầu.".into());
    }
    let mut names = HashSet::new();
    let mut ids = HashSet::new();
    // Include hidden tabs, which are absent from the editor's list.
    for sheet in data["sheets"].as_array().ok_or("Thiếu danh sách tab.")? {
        let props = &sheet["properties"];
        names.insert(
            props["title"]
                .as_str()
                .ok_or("Thiếu tên tab.")?
                .to_ascii_lowercase(),
        );
        ids.insert(
            props
                .get("sheetId")
                .map_or(Some(0), Value::as_u64)
                .ok_or("Mã tab không hợp lệ.")?,
        );
    }
    let mut name = title.to_owned();
    let mut suffix = 2;
    while names.contains(&name.to_ascii_lowercase()) {
        name = format!("{title} ({suffix})");
        suffix += 1;
    }
    // Referencing this ID in the same atomic batch prevents writes to an
    // existing report even if someone else creates a tab after our check.
    let id = loop {
        let n = (Uuid::new_v4().as_u128() & i32::MAX as u128) as i32;
        if n != 0 && !ids.contains(&(n as u64)) {
            break n;
        }
    };
    Ok((id, name))
}

fn report_requests(id: i32, name: &str, report: &IssueReport) -> Result<Vec<Value>, String> {
    let count = report.rows.len() + 2;
    let height = count.max(3); // Always leave a scrollable row under the two frozen rows.
    let range = |start, end| {
        json!({
            "sheetId":id, "startRowIndex":start, "endRowIndex":end,
            "startColumnIndex":0, "endColumnIndex":HEADERS.len()
        })
    };
    let mut rows = Vec::with_capacity(count);
    for i in 0..count {
        let ordinal = i.saturating_sub(1).to_string();
        let cells = report.cells(i, &ordinal);
        let mut values = Vec::new();
        for text in &cells[..if i == 0 { 1 } else { cells.len() }] {
            if text.encode_utf16().count() > 50_000 {
                return Err(format!(
                    "Dòng {} của báo cáo có ô vượt quá 50.000 ký tự.",
                    i + 1
                ));
            }
            // Even strings beginning with '=' and date-like IDs stay literal.
            values.push(json!({"userEnteredValue":{"stringValue":text}}));
        }
        let mut row = json!({});
        row["values"] = Value::Array(values);
        rows.push(row);
    }
    let mut write = json!({"updateCells":{
        "start":{"sheetId":id, "rowIndex":0, "columnIndex":0}, "fields":"userEnteredValue"
    }});
    write["updateCells"]["rows"] = Value::Array(rows);
    let format_row = |row: usize, color: Value| {
        json!({"repeatCell":{
            "range":range(row, row+1), "fields":"userEnteredFormat",
            "cell":{"userEnteredFormat":{
                "backgroundColorStyle":{"rgbColor":color},
                "textFormat":{"bold":true, "fontSize":if row == 0 { 12 } else { 10 },
                    "foregroundColorStyle":{"rgbColor":{"red":1,"green":1,"blue":1}}},
                "horizontalAlignment":"LEFT", "verticalAlignment":"MIDDLE", "wrapStrategy":"WRAP"
            }}
        }})
    };
    let mut requests = vec![
        json!({"addSheet":{"properties":{
            "sheetId":id, "title":name,
            "gridProperties":{"rowCount":height,"columnCount":HEADERS.len(),"frozenRowCount":2}
        }}}),
        write,
        json!({"mergeCells":{"range":range(0,1),"mergeType":"MERGE_ALL"}}),
        format_row(0, json!({"red":0.09,"green":0.2,"blue":0.32})),
        format_row(1, json!({"red":0.04,"green":0.36,"blue":0.39})),
        json!({"repeatCell":{
            "range":range(2,height), "fields":"userEnteredFormat",
            "cell":{"userEnteredFormat":{"wrapStrategy":"WRAP","verticalAlignment":"MIDDLE"}}
        }}),
        json!({"setBasicFilter":{"filter":{"range":range(1,height)}}}),
    ];
    let resize = |dimension: &str, start: usize, end: usize, pixels: i32| {
        json!({
            "updateDimensionProperties":{
                "range":{"sheetId":id, "dimension":dimension, "startIndex":start, "endIndex":end},
                "properties":{"pixelSize":pixels}, "fields":"pixelSize"
            }
        })
    };
    for (col, width) in [70, 150, 92, 170, 220, 360, 240].into_iter().enumerate() {
        requests.push(resize("COLUMNS", col, col + 1, width));
    }
    requests.push(resize("ROWS", 0, 1, 46));
    requests.push(resize("ROWS", 1, 2, 32));
    Ok(requests)
}

fn verify_report(
    book: &str,
    id: i32,
    name: &str,
    report: &IssueReport,
    metadata: &Value,
    values: &Value,
) -> Result<IssueReportResult, String> {
    let info = map_spreadsheet_info(metadata, Some(i64::from(id)))?;
    let id = id.to_string();
    if info.spreadsheet_id != book
        || values["spreadsheetId"].as_str() != Some(book)
        || !info.sheets.iter().any(|s| s.id == id && s.name == name)
    {
        return Err("Không tìm thấy đúng tab báo cáo vừa tạo.".into());
    }
    let rows = values["valueRanges"][0]["values"]
        .as_array()
        .ok_or("Thiếu dữ liệu báo cáo.")?;
    if rows.len() != report.rows.len() + 2 {
        return Err("Số dòng của báo cáo không khớp.".into());
    }
    for (i, row) in rows.iter().enumerate() {
        let ordinal = i.saturating_sub(1).to_string();
        let cells = report.cells(i, &ordinal);
        let actual = row.as_array().ok_or("Dòng báo cáo không hợp lệ.")?;
        // The values API omits empty trailing cells and leaves interior blanks.
        if actual.len() > cells.len()
            || cells.iter().enumerate().any(|(c, &text)| {
                actual
                    .get(c)
                    .map_or(!text.is_empty(), |v| v.as_str() != Some(text))
            })
        {
            return Err(format!("Dữ liệu dòng {} của báo cáo không khớp.", i + 1));
        }
    }
    Ok(IssueReportResult {
        id,
        name: name.to_owned(),
        info,
    })
}

impl GoogleSheetsApi {
    pub async fn create_issue_report(
        &self,
        book: &str,
        report: &IssueReport,
    ) -> Result<IssueReportResult, String> {
        if parse_sheet_url(book)?.spreadsheet_id != book {
            return Err("Mã bảng tính không hợp lệ.".into());
        }
        let before = self.spreadsheet_metadata(book).await?;
        let (id, name) = report_target(book, &before, &report.title)?;
        let requests = report_requests(id, &name, report)?;
        let mut endpoint = url::Url::parse(&format!("{SHEETS_API_BASE}/{book}/values:batchGet"))
            .map_err(|e| format!("Đường dẫn API không hợp lệ: {e}"))?;
        endpoint
            .query_pairs_mut()
            .append_pair(
                "ranges",
                &format!("{}!A1:G{}", quote_sheet_title(&name), report.rows.len() + 2),
            )
            .append_pair("valueRenderOption", "UNFORMATTED_VALUE");
        if let Err(e) = self.write_catalog(book, requests).await {
            if !e.starts_with("OUTCOME_UNKNOWN:") {
                return Err(e);
            }
        }
        // Verify a possibly lost response without creating a second report.
        let verified = async {
            let metadata = self.spreadsheet_metadata(book).await?;
            let values = self.get_authed(endpoint.as_str()).await?;
            verify_report(book, id, &name, report, &metadata, &values)
        }
        .await;
        verified.map_err(|e| format!("OUTCOME_UNKNOWN: Chưa xác nhận được tab “{name}”. Hãy tải lại Google Sheet để kiểm tra trước khi tạo báo cáo khác. ({e})"))
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    const TITLE: &str = "Report 2026-12-17 09-05-01";

    fn report() -> IssueReport {
        serde_json::from_value(json!({
            "title":TITLE, "summary":"Đã kiểm tra 1 tab · 1 lỗi",
            "rows":[{"tab":"1-2","address":"B5","column":"Số, ký hiệu",
                "value":"=1+2","reason":"Sai định dạng","note":""}]
        }))
        .unwrap()
    }

    fn metadata() -> Value {
        json!({"spreadsheetId":"book", "sheets":[
            {"properties":{"title":"1-2"}},
            {"properties":{"sheetId":42,"title":TITLE,"index":1}}
        ]})
    }

    #[test]
    fn new_title_avoids_existing_and_hidden_reports() {
        let mut before = metadata();
        before["sheets"].as_array_mut().unwrap().push(json!({
            "properties":{"sheetId":27, "hidden":true, "title":"report 2026-12-17 09-05-01 (2)"}
        }));
        let (id, name) = report_target("book", &before, TITLE).unwrap();
        assert!(id > 0 && id != 42 && id != 27);
        assert_eq!(name, format!("{TITLE} (3)"));
        assert!(report_target("other", &before, TITLE).is_err());
        assert!(report_target("book", &before, "1-2").is_err());
    }

    #[test]
    fn batch_appends_and_writes_only_literal_strings_to_the_new_tab() {
        let requests = report_requests(42, TITLE, &report()).unwrap();
        let props = &requests[0]["addSheet"]["properties"];
        assert_eq!(props["title"], TITLE);
        assert_eq!(props["sheetId"], 42);
        assert!(props.get("index").is_none());
        assert_eq!(props["gridProperties"]["frozenRowCount"], 2);
        assert_eq!(requests[2]["mergeCells"]["range"]["endColumnIndex"], 7);
        for request in &requests[1..] {
            let (kind, op) = request.as_object().unwrap().iter().next().unwrap();
            let range = match kind.as_str() {
                "updateCells" => &op["start"],
                "setBasicFilter" => &op["filter"]["range"],
                "repeatCell" | "mergeCells" | "updateDimensionProperties" => &op["range"],
                _ => panic!("unexpected request {kind}"),
            };
            assert_eq!(range["sheetId"], 42);
        }
        let rows = requests[1]["updateCells"]["rows"].as_array().unwrap();
        assert_eq!(rows.len(), 3);
        for row in rows {
            for cell in row["values"].as_array().unwrap() {
                assert!(cell["userEnteredValue"]["stringValue"].is_string());
                assert_eq!(cell["userEnteredValue"].as_object().unwrap().len(), 1);
            }
        }
        assert_eq!(
            rows[2]["values"][4]["userEnteredValue"],
            json!({"stringValue":"=1+2"})
        );
    }

    #[test]
    fn readback_requires_matching_id_title_and_text_with_omitted_trailing_blanks() {
        let report = report();
        let data = metadata();
        let mut values = json!({"spreadsheetId":"book","valueRanges":[{"values":[
            [report.summary], HEADERS, ["1","1-2","B5","Số, ký hiệu","=1+2","Sai định dạng"]
        ]}]});
        let check =
            |id, name, values: &Value| verify_report("book", id, name, &report, &data, values);
        let result = check(42, TITLE, &values).unwrap();
        assert_eq!(result.id, "42");
        assert_eq!(result.info.active, "42");
        assert_eq!(result.name, TITLE);
        assert!(check(41, TITLE, &values).is_err());
        assert!(check(42, "1-2", &values).is_err());
        values["valueRanges"][0]["values"][2][4] = json!(3);
        assert!(check(42, TITLE, &values).is_err());
        values["valueRanges"][0]["values"]
            .as_array_mut()
            .unwrap()
            .pop();
        assert!(check(42, TITLE, &values).is_err());
    }

    #[test]
    fn zero_issues_still_has_summary_headers_and_an_unfrozen_row() {
        let mut report = report();
        report.rows.clear();
        report.summary = "Đã kiểm tra 1 tab · 0 lỗi".into();
        let requests = report_requests(42, TITLE, &report).unwrap();
        assert_eq!(
            requests[0]["addSheet"]["properties"]["gridProperties"]["rowCount"],
            3
        );
        assert_eq!(
            requests[1]["updateCells"]["rows"].as_array().unwrap().len(),
            2
        );
        let values =
            json!({"spreadsheetId":"book","valueRanges":[{"values":[[report.summary],HEADERS]}]});
        verify_report("book", 42, TITLE, &report, &metadata(), &values).unwrap();
    }
}
