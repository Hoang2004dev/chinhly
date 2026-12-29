//! Đẩy một tệp Excel thành một tab mới. Tab và toàn bộ nội dung nằm trong một `batchUpdate` nguyên tử.
use super::{GoogleSheetsApi, SHEETS_API_BASE};
use crate::gsheet_grid::{format_request, grid_range, rgb_style};
use crate::gsheet_model::{parse_sheet_url, GSheetMerge};
use serde::{Deserialize, Serialize};
use serde_json::{json, Map, Value};
use std::{collections::HashSet, time::Duration};
use uuid::Uuid;

/// Tạo tab lớn lâu hơn sửa vài ô, nên không dùng `WRITE_TIMEOUT`.
const UPLOAD_TIMEOUT: Duration = Duration::from_secs(90);
const MAX_PAYLOAD: usize = 9 * 1024 * 1024;
const MAX_TITLE: usize = 100;

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ExcelUpload {
    title: String,
    rows: u32,
    cols: u32,
    color: String,
    hide_gridlines: bool,
    /// Mỗi ô là chuỗi, số, đúng/sai hoặc null.
    values: Vec<Vec<Value>>,
    formats: Vec<UploadFormat>,
    merges: Vec<GSheetMerge>,
    columns: Vec<UploadSize>,
    row_sizes: Vec<UploadSize>,
    /// Hàng ngắt dòng không ghi chiều cao trong Excel: [đầu, cuối], tính từ 1.
    autofit: Vec<(u32, u32)>,
    notes: Vec<UploadNote>,
}

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct UploadFormat {
    range: GSheetMerge,
    format: Map<String, Value>,
    #[serde(default)]
    borders: Map<String, Value>,
    #[serde(default)]
    number: Option<UploadNumber>,
}

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct UploadNumber {
    kind: String,
    pattern: String,
}

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct UploadSize {
    start: u32,
    end: u32,
    pixels: u32,
    hidden: bool,
}

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct UploadNote {
    r: u32,
    c: u32,
    text: String,
}

#[derive(Debug, Serialize)]
pub struct ExcelUploadResult {
    id: String,
    name: String,
}

/// Google không phân biệt hoa thường khi so tên tab.
fn name_key(name: &str) -> String {
    name.split_whitespace().collect::<Vec<_>>().join(" ").to_lowercase()
}

fn duplicate(title: &str) -> String {
    format!("DUPLICATE: Google Sheet đã có tab “{title}”. Không đẩy lại file này.")
}

/// Trả về mã cho tab mới, hoặc báo trùng. Xét cả tab ẩn.
fn new_tab_id(book: &str, metadata: &Value, title: &str) -> Result<i32, String> {
    if metadata["spreadsheetId"].as_str() != Some(book) {
        return Err("Google trả về bảng tính không đúng yêu cầu.".into());
    }
    let key = name_key(title);
    let mut ids = HashSet::new();
    for sheet in metadata["sheets"].as_array().ok_or("Thiếu danh sách tab.")? {
        let props = &sheet["properties"];
        if name_key(props["title"].as_str().ok_or("Thiếu tên tab.")?) == key {
            return Err(duplicate(title));
        }
        ids.insert(props["sheetId"].as_i64().unwrap_or(0));
    }
    Ok(loop {
        let id = (Uuid::new_v4().as_u128() & i32::MAX as u128) as i32;
        if id != 0 && !ids.contains(&i64::from(id)) {
            break id;
        }
    })
}

fn has_tab(metadata: &Value, id: i32, title: &str) -> bool {
    metadata["sheets"].as_array().is_some_and(|sheets| {
        sheets.iter().any(|s| {
            s["properties"]["sheetId"].as_i64() == Some(i64::from(id))
                && s["properties"]["title"].as_str() == Some(title)
        })
    })
}

fn cell_data(value: &Value) -> Result<Value, String> {
    Ok(match value {
        Value::Null => json!({}),
        // Chuỗi luôn giữ nguyên là chữ: "007", "1-2" và "=A1" không bị Google đổi thành số, ngày hay công thức.
        Value::String(s) if s.encode_utf16().count() <= 50_000 => json!({"userEnteredValue":{"stringValue":s}}),
        Value::String(_) => return Err("Có ô vượt quá 50.000 ký tự.".into()),
        Value::Number(n) => json!({"userEnteredValue":{"numberValue":n}}),
        Value::Bool(b) => json!({"userEnteredValue":{"boolValue":b}}),
        _ => return Err("Nội dung ô không hợp lệ.".into()),
    })
}

impl UploadFormat {
    fn request(&self, sheet: i32) -> Result<Value, String> {
        let range = grid_range(sheet, &self.range)?;
        let mut request = if self.format.is_empty() {
            json!({"repeatCell":{"range":range,"cell":{"userEnteredFormat":{}},"fields":""}})
        } else {
            format_request(range, &self.format)?
        };
        let mut fields: Vec<String> = request["repeatCell"]["fields"]
            .as_str()
            .filter(|s| !s.is_empty())
            .map(|s| vec![s.to_string()])
            .unwrap_or_default();
        let target = &mut request["repeatCell"]["cell"]["userEnteredFormat"];
        for (side, edge) in &self.borders {
            let style = edge["style"].as_str().unwrap_or_default();
            if !matches!(side.as_str(), "left" | "right" | "top" | "bottom")
                || !matches!(style, "SOLID" | "SOLID_MEDIUM" | "SOLID_THICK" | "DOTTED" | "DASHED" | "DOUBLE")
            {
                return Err("Đường viền không hợp lệ.".into());
            }
            target["borders"][side] = json!({"style":style, "colorStyle":rgb_style(&edge["color"])?});
            fields.push(format!("userEnteredFormat.borders.{side}"));
        }
        if let Some(number) = &self.number {
            if !matches!(number.kind.as_str(), "TEXT" | "NUMBER" | "PERCENT" | "DATE" | "TIME" | "DATE_TIME") {
                return Err("Kiểu số không hợp lệ.".into());
            }
            target["numberFormat"] = json!({"type":number.kind, "pattern":number.pattern});
            fields.push("userEnteredFormat.numberFormat".into());
        }
        if fields.is_empty() {
            return Err("Chưa chọn thuộc tính định dạng.".into());
        }
        request["repeatCell"]["fields"] = json!(fields.join(","));
        Ok(request)
    }
}

impl ExcelUpload {
    fn validate(&self) -> Result<(), String> {
        if self.title.trim().is_empty() || self.title.chars().count() > MAX_TITLE {
            return Err("Tên tab phải có từ 1 đến 100 ký tự.".into());
        }
        if self.rows == 0
            || self.cols == 0
            || self.values.len() > self.rows as usize
            || self.values.iter().any(|row| row.len() > self.cols as usize)
        {
            return Err("Kích thước dữ liệu Excel không hợp lệ.".into());
        }
        Ok(())
    }

    fn requests(&self, id: i32) -> Result<Vec<Value>, String> {
        let mut props = json!({
            "sheetId":id, "title":self.title,
            "gridProperties":{"rowCount":self.rows,"columnCount":self.cols,"hideGridlines":self.hide_gridlines}
        });
        if !self.color.is_empty() {
            props["tabColorStyle"] = rgb_style(&json!(self.color))?;
        }
        let mut requests = vec![json!({"addSheet":{"properties":props}})];
        if !self.values.is_empty() {
            let rows = self
                .values
                .iter()
                .map(|row| {
                    let cells = row.iter().map(cell_data).collect::<Result<Vec<_>, _>>()?;
                    Ok(json!({ "values": cells }))
                })
                .collect::<Result<Vec<_>, String>>()?;
            requests.push(json!({"updateCells":{
                "start":{"sheetId":id,"rowIndex":0,"columnIndex":0}, "rows":rows, "fields":"userEnteredValue"
            }}));
        }
        for format in &self.formats {
            requests.push(format.request(id)?);
        }
        for range in &self.merges {
            requests.push(json!({"mergeCells":{"range":grid_range(id, range)?,"mergeType":"MERGE_ALL"}}));
        }
        for (dimension, sizes) in [("COLUMNS", &self.columns), ("ROWS", &self.row_sizes)] {
            for size in sizes {
                if size.start == 0 || size.end < size.start {
                    return Err("Kích thước hàng/cột không hợp lệ.".into());
                }
                requests.push(json!({"updateDimensionProperties":{
                    "range":{"sheetId":id,"dimension":dimension,"startIndex":size.start - 1,"endIndex":size.end},
                    "properties":{"pixelSize":size.pixels.max(2),"hiddenByUser":size.hidden},
                    "fields":"pixelSize,hiddenByUser"
                }}));
            }
        }
        for &(start, end) in &self.autofit {
            if start == 0 || end < start {
                return Err("Kích thước hàng/cột không hợp lệ.".into());
            }
            requests.push(json!({"autoResizeDimensions":{"dimensions":{
                "sheetId":id,"dimension":"ROWS","startIndex":start - 1,"endIndex":end
            }}}));
        }
        for note in &self.notes {
            let range = GSheetMerge { r1: note.r, c1: note.c, r2: note.r, c2: note.c };
            requests.push(json!({"repeatCell":{
                "range":grid_range(id, &range)?, "cell":{"note":note.text}, "fields":"note"
            }}));
        }
        Ok(requests)
    }
}

impl GoogleSheetsApi {
    pub async fn upload_excel(&self, book: &str, upload: &ExcelUpload) -> Result<ExcelUploadResult, String> {
        if parse_sheet_url(book)?.spreadsheet_id != book {
            return Err("Mã bảng tính không hợp lệ.".into());
        }
        upload.validate()?;
        // Đọc lại ngay trước khi ghi (chỉ lấy sheetId/title/hidden): người khác có thể vừa tạo tab cùng tên.
        let id = new_tab_id(book, &self.tab_names_metadata(book).await?, &upload.title)?;
        let body = serde_json::to_vec(&json!({ "requests": upload.requests(id)? })).map_err(|e| e.to_string())?;
        if body.len() > MAX_PAYLOAD {
            return Err("File quá lớn để đẩy thành một tab trong một lượt. Hãy tách nhỏ file.".into());
        }
        let request = self
            .http
            .post(format!("{SHEETS_API_BASE}/{book}:batchUpdate"))
            .timeout(UPLOAD_TIMEOUT)
            .header("Content-Type", "application/json")
            .body(body);
        let done = || ExcelUploadResult { id: id.to_string(), name: upload.title.clone() };
        match self.write_authed(request).await {
            Ok(_) => Ok(done()),
            // Google tự từ chối tên trùng nếu tab vừa được tạo sau lần đọc ở trên.
            Err(e) if e.contains("already exists") => Err(duplicate(&upload.title)),
            // Mất phản hồi: tìm đúng mã tab vừa tạo, không gửi lại.
            Err(e) if e.starts_with("NETWORK:") => match self.tab_names_metadata(book).await {
                Ok(metadata) if has_tab(&metadata, id, &upload.title) => Ok(done()),
                _ => Err(format!(
                    "OUTCOME_UNKNOWN: Chưa xác nhận được tab “{}”. Hãy kiểm tra lại danh sách tab trước khi đẩy tiếp. ({e})",
                    upload.title
                )),
            },
            Err(e) => Err(e),
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn upload() -> ExcelUpload {
        serde_json::from_value(json!({
            "title":"01-02","rows":3,"cols":2,"color":"#FF0000","hideGridlines":false,
            "values":[["007","=A1"],[45000,true],[null,"1-2"]],
            "formats":[
                {"range":{"r1":1,"c1":1,"r2":3,"c2":2},"format":{"font":"Times New Roman","size":15,"bold":true,"wrap":true},
                 "borders":{"top":{"style":"SOLID","color":"#000000"}}},
                {"range":{"r1":2,"c1":1,"r2":2,"c2":1},"format":{},"number":{"kind":"DATE","pattern":"dd/mm/yyyy"}}
            ],
            "merges":[{"r1":1,"c1":1,"r2":1,"c2":2}],
            "columns":[{"start":1,"end":2,"pixels":90,"hidden":false}],
            "rowSizes":[{"start":2,"end":2,"pixels":0,"hidden":true}],
            "autofit":[[3,3]],
            "notes":[{"r":1,"c":1,"text":"Ghi chú"}]
        }))
        .unwrap()
    }

    #[test]
    fn duplicate_names_are_refused_including_hidden_tabs_and_letter_case() {
        let data = json!({"spreadsheetId":"book","sheets":[
            {"properties":{"title":"01-02"}},
            {"properties":{"sheetId":7,"title":"Hồ  Sơ ĐẤT","hidden":true}}
        ]});
        for title in ["01-02", "hồ sơ đất", " Hồ Sơ Đất "] {
            assert!(new_tab_id("book", &data, title).unwrap_err().starts_with("DUPLICATE:"), "{title}");
        }
        let id = new_tab_id("book", &data, "01-03").unwrap();
        assert!(id > 0 && id != 7);
        assert!(new_tab_id("other", &data, "01-03").is_err());
    }

    #[test]
    fn one_batch_creates_the_tab_first_and_touches_only_that_tab() {
        let requests = upload().requests(42).unwrap();
        let props = &requests[0]["addSheet"]["properties"];
        assert_eq!((&props["title"], &props["sheetId"]), (&json!("01-02"), &json!(42)));
        assert!(props.get("index").is_none());
        for request in &requests[1..] {
            let (kind, op) = request.as_object().unwrap().iter().next().unwrap();
            let range = match kind.as_str() {
                "updateCells" => &op["start"],
                "autoResizeDimensions" => &op["dimensions"],
                "repeatCell" | "mergeCells" | "updateDimensionProperties" => &op["range"],
                _ => panic!("unexpected request {kind}"),
            };
            assert_eq!(range["sheetId"], 42);
        }
        let rows = &requests[1]["updateCells"]["rows"];
        assert_eq!(rows[0]["values"][0], json!({"userEnteredValue":{"stringValue":"007"}}));
        assert_eq!(rows[0]["values"][1], json!({"userEnteredValue":{"stringValue":"=A1"}}));
        assert_eq!(rows[1]["values"][0], json!({"userEnteredValue":{"numberValue":45000}}));
        assert_eq!(rows[1]["values"][1], json!({"userEnteredValue":{"boolValue":true}}));
        assert_eq!(rows[2]["values"][0], json!({}));
    }

    #[test]
    fn formats_list_every_written_field() {
        let requests = upload().requests(42).unwrap();
        let first = &requests[2]["repeatCell"];
        let fields = first["fields"].as_str().unwrap();
        assert!(fields.contains("userEnteredFormat.textFormat.fontFamily"));
        assert!(fields.ends_with("userEnteredFormat.borders.top"));
        assert_eq!(first["cell"]["userEnteredFormat"]["borders"]["top"]["style"], "SOLID");
        let date = &requests[3]["repeatCell"];
        assert_eq!(date["fields"], "userEnteredFormat.numberFormat");
        assert_eq!(date["cell"]["userEnteredFormat"]["numberFormat"], json!({"type":"DATE","pattern":"dd/mm/yyyy"}));
    }

    #[test]
    fn invalid_sizes_titles_and_values_are_rejected() {
        let mut bad = upload();
        bad.title = "x".repeat(101);
        assert!(bad.validate().is_err());
        let mut bad = upload();
        bad.rows = 2;
        assert!(bad.validate().is_err());
        let mut bad = upload();
        bad.values[0][0] = json!([1]);
        assert!(bad.requests(42).is_err());
        assert!(upload().validate().is_ok());
    }

    #[test]
    fn a_lost_response_is_confirmed_only_by_the_exact_new_tab() {
        let data = json!({"sheets":[{"properties":{"sheetId":42,"title":"01-02"}}]});
        assert!(has_tab(&data, 42, "01-02"));
        assert!(!has_tab(&data, 41, "01-02"));
        assert!(!has_tab(&data, 42, "01-03"));
    }
}
