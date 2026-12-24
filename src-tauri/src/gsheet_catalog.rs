//! Chuẩn hóa toàn bộ một tab "Mục lục văn bản" trên Google Sheets theo mẫu `01-01`
//! (xem `excel_googlesheet_rules.md` của dự án Chỉnh lý hồ sơ).
//!
//! Quy trình an toàn (giống `tools/format_gsheet_safe.py`):
//! 1. Đọc `userEnteredValue` + `formattedValue` TRƯỚC khi đổi định dạng.
//! 2. Ghi lại dạng chuỗi (`RAW`) cho mọi ô dữ liệu đang giữ số/ngày ngầm (cột C, F…),
//!    để khi khóa `TEXT` không lộ số serial (`39449`, `46054`).
//! 3. Sau đó mới gửi `batchUpdate`: gộp tiêu đề, độ rộng cột, phông, căn lề, viền,
//!    tự giãn hàng và cắt bỏ hàng/cột trống thừa.
//!
//! Module này chỉ lập kế hoạch (thuần dữ liệu, dễ kiểm thử); phần gọi HTTP nằm ở
//! `google_sheets.rs`.

use crate::gsheet_model::a1_cell;
use serde::{Deserialize, Serialize};
use serde_json::{json, Value};

/// Độ rộng cột chuẩn (pixel Google Sheets) cho `A`→`G`. Cột `H` trở đi giữ nguyên.
pub const CATALOG_COL_WIDTHS: [u32; 7] = [46, 140, 100, 310, 110, 75, 70];
pub const CATALOG_FONT: &str = "Times New Roman";
pub const CATALOG_FONT_SIZE: u32 = 15;
const HEADER_ROWS: usize = 4;
const TITLE_ROWS: usize = 3;
const EXPECTED_HEADERS: [&str; 7] = [
    "STT",
    "Số, ký hiệu văn bản",
    "Ngày tháng văn bản",
    "Tên loại và trích yếu nội dung văn bản",
    "Tác giả văn bản",
    "Tờ số/ Trang số",
    "Ghi chú",
];
/// Cột G "Ghi chú" (0-based).
const NOTE_COL: usize = 6;
const MAX_FIXED_SAMPLE: usize = 30;

#[derive(Debug, Clone, Copy, Deserialize)]
#[serde(rename_all = "camelCase", default)]
pub struct CatalogFormatOptions {
    /// Đổi màu chữ của tiêu đề và dữ liệu về đen theo mẫu 01-01.
    pub black_text: bool,
    /// Đặt nền trắng cho toàn bảng (xóa cả ô tô đỏ).
    pub white_background: bool,
    /// Xóa các hàng dữ liệu không có nội dung nằm giữa bảng.
    pub remove_empty_rows: bool,
    /// Cắt bỏ hàng/cột trống thừa ngoài bảng (rowCount/columnCount).
    pub trim_grid: bool,
    /// Ẩn các cột từ `H` trở đi; dữ liệu vẫn được giữ. Tắt thì giữ nguyên trạng thái ẩn/hiện.
    pub hide_extra_cols: bool,
    /// Hiện lại các cột đang ẩn từ `H` trở đi. Bỏ qua nếu `hide_extra_cols` cũng bật.
    pub show_extra_cols: bool,
    /// Xóa toàn bộ nội dung cột G "Ghi chú" từ hàng 5; tiêu đề cột được giữ.
    pub clear_notes: bool,
}

impl CatalogFormatOptions {
    /// Phần dữ liệu cần đọc để lập kế hoạch; chỉ lấy định dạng từng đoạn chữ khi giữ màu chữ.
    #[cfg(feature = "desktop")]
    pub fn read_fields(&self) -> String {
        let runs = if self.black_text { "" } else { ",textFormatRuns" };
        format!("sheets(properties(sheetId,title,gridProperties(rowCount,columnCount,frozenRowCount,frozenColumnCount)),merges,data(startRow,startColumn,columnMetadata(hiddenByUser),rowData(values(userEnteredValue,formattedValue{runs}))))")
    }
}

impl Default for CatalogFormatOptions {
    fn default() -> Self {
        Self {
            black_text: true,
            white_background: false,
            remove_empty_rows: true,
            trim_grid: true,
            hide_extra_cols: false,
            show_extra_cols: false,
            clear_notes: false,
        }
    }
}

#[derive(Debug, Default, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct CatalogFormatReport {
    pub sheet_title: String,
    /// 7 (`A`→`G`) hoặc 8 (có cột `H`).
    pub column_count: u32,
    /// Hàng cuối của bảng sau khi chuẩn hóa (1-based).
    pub last_row: u32,
    pub data_rows: u32,
    pub fixed_count: u32,
    /// Một phần danh sách ô được ghi lại dạng chuỗi (tối đa 30).
    pub fixed_cells: Vec<String>,
    /// Hàng trống ở giữa bảng bị xóa (số hàng gốc, 1-based).
    pub removed_rows: Vec<u32>,
    pub trimmed_rows: u32,
    pub trimmed_cols: u32,
    /// Số cột từ `H` trở đi được ẩn.
    pub hidden_cols: u32,
    /// Số cột đang ẩn từ `H` trở đi được hiện lại.
    pub shown_cols: u32,
    /// Số ô có nội dung ở cột "Ghi chú" bị xóa.
    pub cleared_notes: u32,
    pub merged_title_rows: Vec<u32>,
    pub unmerged: u32,
    pub warnings: Vec<String>,
    /// Số yêu cầu `updateCells` xóa ghi chú và ghi lại chuỗi (đứng đầu `requests`).
    #[serde(skip)]
    pub value_requests: u32,
    pub applied: bool,
}

#[derive(Debug, Default)]
pub struct CatalogFormatPlan {
    pub report: CatalogFormatReport,
    /// Yêu cầu cho `spreadsheets:batchUpdate` (ghi chuỗi trước, định dạng sau).
    pub requests: Vec<Value>,
}

#[derive(Debug, Default, Clone)]
struct SrcCell {
    text: String,
    string: Option<String>,
    text_runs: Vec<Value>,
    non_text: bool,
    number: Option<f64>,
    formula: bool,
}

impl SrcCell {
    fn filled(&self) -> bool {
        !self.text.trim().is_empty() || self.formula
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
struct Rect {
    r1: usize,
    r2: usize,
    c1: usize,
    c2: usize,
}

fn as_usize(v: Option<&Value>) -> usize {
    v.and_then(Value::as_u64).unwrap_or(0) as usize
}

fn parse_cell(v: &Value) -> SrcCell {
    let uev = v.get("userEnteredValue");
    let text = v
        .get("formattedValue")
        .and_then(Value::as_str)
        .unwrap_or_default()
        .to_owned();
    let string = uev
        .and_then(|u| u.get("stringValue"))
        .and_then(Value::as_str)
        .map(str::to_owned);
    let number = uev.and_then(|u| u.get("numberValue")).and_then(Value::as_f64);
    let boolean = uev.and_then(|u| u.get("boolValue")).is_some();
    let formula = uev.and_then(|u| u.get("formulaValue")).is_some();
    // A string cell without a formatted value still shows its text.
    let text = if text.is_empty() {
        string.clone().unwrap_or_default()
    } else {
        text
    };
    SrcCell {
        text,
        string,
        text_runs: v
            .get("textFormatRuns")
            .and_then(Value::as_array)
            .cloned()
            .unwrap_or_default(),
        non_text: number.is_some() || boolean,
        number,
        formula,
    }
}

fn parse_grid(sheet: &Value) -> Vec<Vec<SrcCell>> {
    let mut grid: Vec<Vec<SrcCell>> = Vec::new();
    for block in sheet
        .get("data")
        .and_then(Value::as_array)
        .into_iter()
        .flatten()
    {
        let r0 = as_usize(block.get("startRow"));
        let c0 = as_usize(block.get("startColumn"));
        for (ri, row) in block
            .get("rowData")
            .and_then(Value::as_array)
            .into_iter()
            .flatten()
            .enumerate()
        {
            let r = r0 + ri;
            if grid.len() <= r {
                grid.resize_with(r + 1, Vec::new);
            }
            for (ci, cell) in row
                .get("values")
                .and_then(Value::as_array)
                .into_iter()
                .flatten()
                .enumerate()
            {
                let c = c0 + ci;
                let line = &mut grid[r];
                if line.len() <= c {
                    line.resize_with(c + 1, SrcCell::default);
                }
                line[c] = parse_cell(cell);
            }
        }
    }
    grid
}

fn parse_merges(sheet: &Value) -> Vec<Rect> {
    sheet
        .get("merges")
        .and_then(Value::as_array)
        .into_iter()
        .flatten()
        .map(|m| Rect {
            r1: as_usize(m.get("startRowIndex")),
            r2: as_usize(m.get("endRowIndex")),
            c1: as_usize(m.get("startColumnIndex")),
            c2: as_usize(m.get("endColumnIndex")),
        })
        .filter(|m| m.r2 > m.r1 && m.c2 > m.c1)
        .collect()
}

fn header_key(s: &str) -> String {
    s.split_whitespace()
        .collect::<Vec<_>>()
        .join(" ")
        .to_lowercase()
        .replace(" /", "/")
        .replace("/ ", "/")
}

fn parse_dmy(s: &str) -> Option<(u32, u32, i64)> {
    let parts: Vec<&str> = s.trim().split('/').collect();
    if parts.len() != 3 {
        return None;
    }
    let ok = |p: &str, min: usize, max: usize| {
        (min..=max).contains(&p.len()) && p.bytes().all(|b| b.is_ascii_digit())
    };
    if !ok(parts[0], 1, 2) || !ok(parts[1], 1, 2) || !ok(parts[2], 4, 4) {
        return None;
    }
    Some((
        parts[0].parse().ok()?,
        parts[1].parse().ok()?,
        parts[2].parse().ok()?,
    ))
}

fn parse_iso(s: &str) -> Option<(i64, u32, u32)> {
    let parts: Vec<&str> = s.trim().split('-').collect();
    if parts.len() != 3
        || parts[0].len() != 4
        || !parts[0].starts_with("20")
        || !(1..=2).contains(&parts[1].len())
        || !(1..=2).contains(&parts[2].len())
        || !parts.iter().all(|p| p.bytes().all(|b| b.is_ascii_digit()))
    {
        return None;
    }
    Some((
        parts[0].parse().ok()?,
        parts[1].parse().ok()?,
        parts[2].parse().ok()?,
    ))
}

/// Google/Excel serial (epoch 1899-12-30) → (day, month, year).
fn serial_to_date(serial: f64) -> (u32, u32, i64) {
    // Howard Hinnant's civil_from_days, with days counted from 1970-01-01.
    let z = serial.floor() as i64 - 25569 + 719_468;
    let era = z.div_euclid(146_097);
    let doe = z.rem_euclid(146_097);
    let yoe = (doe - doe / 1460 + doe / 36_524 - doe / 146_096) / 365;
    let doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
    let mp = (5 * doy + 2) / 153;
    let day = (doy - (153 * mp + 2) / 5 + 1) as u32;
    let month = if mp < 10 { mp + 3 } else { mp - 9 } as u32;
    let year = yoe + era * 400 + i64::from(month <= 2);
    (day, month, year)
}

fn is_date_serial(n: f64) -> bool {
    (25_000.0..=60_000.0).contains(&n)
}

/// Trả về chuỗi an toàn cần ghi lại (RAW) cho ô dữ liệu, hoặc `None` nếu giữ nguyên.
fn recover_text(col: usize, cell: &SrcCell) -> Option<String> {
    if cell.formula {
        return None;
    }
    let f = cell.text.trim();
    if !cell.non_text {
        let s = cell.string.as_deref()?;
        if col == 2 {
            if let Some((d, m, y)) = parse_dmy(s) {
                let padded = format!("{d:02}/{m:02}/{y:04}");
                return (padded != s).then_some(padded);
            }
        }
        let trimmed = s.trim();
        return (trimmed != s).then(|| trimmed.to_owned());
    }
    let number = cell.number;
    match col {
        // C: Ngày tháng văn bản → dd/mm/yyyy
        2 => {
            if let Some((d, m, y)) = parse_dmy(f) {
                return Some(format!("{d:02}/{m:02}/{y:04}"));
            }
            match number {
                Some(n) if is_date_serial(n) => {
                    let (d, m, y) = serial_to_date(n);
                    Some(format!("{d:02}/{m:02}/{y:04}"))
                }
                _ => Some(f.to_owned()),
            }
        }
        // F: Tờ số/ Trang số → "1", "01", "1-2"
        5 => match number {
            Some(n) if is_date_serial(n) => {
                if !f.is_empty() && !f.bytes().all(|b| b.is_ascii_digit()) {
                    if let Some((a, b, y)) = parse_dmy(f) {
                        if (2000..2100).contains(&y) {
                            return Some(format!("{a}-{b}"));
                        }
                    }
                    if let Some((_, m, d)) = parse_iso(f) {
                        return Some(format!("{d}-{m}"));
                    }
                    return Some(f.to_owned());
                }
                let (d, m, _) = serial_to_date(n);
                Some(format!("{d}-{m}"))
            }
            Some(n) if f.is_empty() => Some(format!("{}", n.trunc() as i64)),
            _ => Some(f.to_owned()),
        },
        _ => {
            if f.is_empty() {
                number.map(|n| {
                    if n.fract() == 0.0 {
                        format!("{}", n as i64)
                    } else {
                        n.to_string()
                    }
                })
            } else {
                Some(f.to_owned())
            }
        }
    }
}

fn grid_range(sheet_id: i64, r1: usize, r2: usize, c1: usize, c2: usize) -> Value {
    json!({"sheetId": sheet_id, "startRowIndex": r1, "endRowIndex": r2,
           "startColumnIndex": c1, "endColumnIndex": c2})
}

fn black() -> Value {
    json!({"red": 0.0, "green": 0.0, "blue": 0.0})
}

fn repeat_format(range: Value, header: bool, text: bool, options: CatalogFormatOptions) -> Value {
    let mut cell = json!({});
    let mut format = json!({
        "textFormat": {
            "fontFamily": CATALOG_FONT,
            "fontSize": CATALOG_FONT_SIZE,
            "bold": header,
            "italic": false,
            "underline": false,
            "strikethrough": false
        },
        "horizontalAlignment": "CENTER",
        "verticalAlignment": "MIDDLE",
        "wrapStrategy": "WRAP"
    });
    let mut fields = vec![
        "userEnteredFormat.horizontalAlignment",
        "userEnteredFormat.verticalAlignment",
        "userEnteredFormat.wrapStrategy",
    ];
    if options.black_text {
        format["textFormat"]["foregroundColor"] = black();
        format["textFormat"]["foregroundColorStyle"] = json!({"rgbColor": black()});
        // Màu riêng từng đoạn có thể ghi đè màu chữ của cả ô.
        cell["textFormatRuns"] = json!([]);
        fields.extend(["userEnteredFormat.textFormat", "textFormatRuns"]);
    } else {
        // Chỉ ghi các thuộc tính cần chuẩn hóa để giữ cả màu RGB và màu chủ đề.
        fields.extend([
            "userEnteredFormat.textFormat.fontFamily",
            "userEnteredFormat.textFormat.fontSize",
            "userEnteredFormat.textFormat.bold",
            "userEnteredFormat.textFormat.italic",
            "userEnteredFormat.textFormat.underline",
            "userEnteredFormat.textFormat.strikethrough",
        ]);
    }
    if text {
        format["numberFormat"] = json!({"type": "TEXT"});
        fields.push("userEnteredFormat.numberFormat");
    }
    if options.white_background {
        let white = json!({"red": 1.0, "green": 1.0, "blue": 1.0});
        format["backgroundColor"] = white.clone();
        format["backgroundColorStyle"] = json!({"rgbColor": white});
    }
    // Hàng 1–4 mặc định bỏ nền. Các hàng dữ liệu chỉ đổi nền khi được chọn.
    if header || options.white_background {
        fields.push("userEnteredFormat.backgroundColor");
        fields.push("userEnteredFormat.backgroundColorStyle");
    }
    cell["userEnteredFormat"] = format;
    json!({"repeatCell": {"range": range, "cell": cell, "fields": fields.join(",")}})
}

// Ghi lại userEnteredValue sẽ xóa màu từng đoạn. Dời các mốc UTF-16 theo
// khoảng trắng bị cắt và số 0 thêm trước ngày/tháng trong recover_text.
fn adjusted_text_runs(original: &str, updated: &str, runs: &[Value]) -> Vec<Value> {
    let trimmed = original.trim();
    let prefix_bytes = original.len() - original.trim_start().len();
    let leading = original[..prefix_bytes].encode_utf16().count();
    let length = trimmed.encode_utf16().count();
    let mut padding = Vec::new();
    if trimmed != updated {
        let mut offset = 0;
        for part in trimmed.split('/').take(2) {
            if part.len() == 1 {
                padding.push(offset);
            }
            offset += part.len() + 1;
        }
    }
    let mut adjusted = Vec::new();
    for run in runs {
        let start = as_usize(run.get("startIndex")).saturating_sub(leading);
        if start >= length {
            break;
        }
        if start == 0 {
            // Chỉ giữ định dạng cuối cùng có hiệu lực ở ký tự đầu tiên còn lại.
            adjusted.clear();
        }
        let mut shifted = run.clone();
        shifted["startIndex"] = json!(start + padding.iter().filter(|&&pos| pos < start).count());
        adjusted.push(shifted);
    }
    adjusted
}

fn borders(range: Value, solid: bool) -> Value {
    let edge = if solid {
        json!({"style": "SOLID", "width": 1, "color": black(), "colorStyle": {"rgbColor": black()}})
    } else {
        json!({"style": "NONE"})
    };
    json!({"updateBorders": {"range": range, "top": edge, "bottom": edge, "left": edge,
        "right": edge, "innerHorizontal": edge, "innerVertical": edge}})
}

/// Lập kế hoạch chuẩn hóa cho một sheet đọc bằng `spreadsheets.get`
/// (`userEnteredValue`, `formattedValue` và `textFormatRuns` khi giữ màu chữ).
pub fn plan_catalog_format(
    sheet: &Value,
    options: CatalogFormatOptions,
) -> Result<CatalogFormatPlan, String> {
    let props = sheet.get("properties").ok_or("Thiếu thông tin sheet.")?;
    let title = props
        .get("title")
        .and_then(Value::as_str)
        .unwrap_or_default()
        .to_owned();
    let sheet_id = props.get("sheetId").and_then(Value::as_i64).unwrap_or(0);
    let gp = props.get("gridProperties");
    let cur_rows = as_usize(gp.and_then(|g| g.get("rowCount")));
    let cur_cols = as_usize(gp.and_then(|g| g.get("columnCount")));
    let frozen_rows = as_usize(gp.and_then(|g| g.get("frozenRowCount")));
    let frozen_cols = as_usize(gp.and_then(|g| g.get("frozenColumnCount")));

    let grid = parse_grid(sheet);
    let empty = SrcCell::default();
    let at = |r: usize, c: usize| grid.get(r).and_then(|row| row.get(c)).unwrap_or(&empty);

    if header_key(&at(3, 0).text) != "stt" {
        return Err(format!(
            "NOT_CATALOG: Sheet \"{title}\" chưa đúng mẫu mục lục: ô A4 phải là \"STT\" (hàng 4 là tiêu đề cột). Không định dạng để tránh làm hỏng dữ liệu."
        ));
    }
    let has_h = at(3, 7).filled();
    let col_count = if has_h { 8 } else { 7 };
    let mut report = CatalogFormatReport {
        sheet_title: title.clone(),
        column_count: col_count as u32,
        ..Default::default()
    };
    for (c, expected) in EXPECTED_HEADERS.iter().enumerate() {
        let actual = at(3, c).text.trim().to_owned();
        if header_key(&actual) != header_key(expected) {
            report.warnings.push(format!(
                "Tiêu đề {} là \"{}\" (chuẩn: \"{}\").",
                a1_cell(4, c as u32 + 1),
                actual,
                expected
            ));
        }
    }
    if has_h {
        let h = header_key(&at(3, 7).text);
        if h != "hồ sơ kèm theo" && h != "mshskt" {
            report.warnings.push(format!(
                "Tiêu đề H4 là \"{}\" (chuẩn: \"Hồ sơ kèm theo\" hoặc \"MSHSKT\").",
                at(3, 7).text.trim()
            ));
        }
    }

    // Chỉ xóa khi G4 đúng là "Ghi chú", tránh xóa nhầm cột khác ở sheet lệch mẫu.
    let clear_notes = options.clear_notes
        && header_key(&at(3, NOTE_COL).text) == header_key(EXPECTED_HEADERS[NOTE_COL]);
    if options.clear_notes && !clear_notes {
        report
            .warnings
            .push("Ô G4 không phải \"Ghi chú\"; không xóa nội dung cột G.".into());
    }

    // Ghi chú sắp bị xóa thì không còn tính là nội dung của hàng.
    let content = |r: usize| {
        (1..col_count).any(|c| !(clear_notes && c == NOTE_COL) && at(r, c).filled())
    };
    let outside = |r: usize| {
        grid.get(r)
            .map(|row| row.iter().skip(col_count).any(SrcCell::filled))
            .unwrap_or(false)
    };
    let mut last = HEADER_ROWS; // exclusive 0-based end == 1-based last row
    for r in HEADER_ROWS..grid.len() {
        if content(r) {
            last = r + 1;
        }
    }

    // Hàng trống ở giữa bảng (chỉ có STT hoặc trống hoàn toàn).
    let mut removed: Vec<usize> = Vec::new();
    for r in HEADER_ROWS..last {
        if content(r) {
            continue;
        }
        if outside(r) {
            report.warnings.push(format!(
                "Hàng {} trống trong bảng nhưng có dữ liệu ngoài cột {}; giữ nguyên.",
                r + 1,
                if has_h { "H" } else { "G" }
            ));
        } else if options.remove_empty_rows {
            removed.push(r);
        } else {
            report
                .warnings
                .push(format!("Hàng {} không có dữ liệu.", r + 1));
        }
    }
    report.removed_rows = removed.iter().map(|r| *r as u32 + 1).collect();
    let final_last = last - removed.len();
    report.last_row = final_last as u32;
    report.data_rows = (final_last - HEADER_ROWS) as u32;

    // Bước 2: ghi lại chuỗi (stringValue, không parse) cho các ô đang giữ số/ngày ngầm.
    // Đặt đầu batchUpdate (tọa độ gốc, trước khi xóa hàng và khóa TEXT) để cả sheet
    // được chuẩn hóa trong MỘT lần ghi nguyên tử: ít tốn quota, không dở dang.
    let mut requests = Vec::new();
    if clear_notes {
        // Tới hết vùng có dữ liệu, kể cả ghi chú nằm dưới hàng cuối của bảng.
        report.cleared_notes = (HEADER_ROWS..grid.len())
            .filter(|&r| !at(r, NOTE_COL).text.is_empty() || at(r, NOTE_COL).formula)
            .count() as u32;
        if report.cleared_notes > 0 {
            // `updateCells` không kèm `rows` sẽ xóa giá trị của cả vùng.
            requests.push(json!({"updateCells": {
                "range": grid_range(sheet_id, HEADER_ROWS, grid.len(), NOTE_COL, NOTE_COL + 1),
                "fields": "userEnteredValue"
            }}));
        }
    }
    for r in HEADER_ROWS..last {
        if removed.binary_search(&r).is_ok() {
            continue;
        }
        let mut run: Option<(usize, Vec<Value>)> = None;
        let flush = |run: &mut Option<(usize, Vec<Value>)>, requests: &mut Vec<Value>| {
            if let Some((start, values)) = run.take() {
                let end = start + values.len();
                let fields = if values.iter().any(|v| v.get("textFormatRuns").is_some()) {
                    "userEnteredValue,textFormatRuns"
                } else {
                    "userEnteredValue"
                };
                requests.push(json!({"updateCells": {
                    "range": grid_range(sheet_id, r, r + 1, start, end),
                    "rows": [{"values": values}],
                    "fields": fields
                }}));
            }
        };
        for c in 1..col_count {
            let cell = at(r, c);
            let fixed = if clear_notes && c == NOTE_COL {
                None
            } else {
                recover_text(c, cell)
            };
            match fixed {
                Some(text) => {
                    let address = a1_cell(r as u32 + 1, c as u32 + 1);
                    if report.fixed_cells.len() < MAX_FIXED_SAMPLE {
                        report.fixed_cells.push(address);
                    }
                    report.fixed_count += 1;
                    let mut value = json!({"userEnteredValue": {"stringValue": text}});
                    if !options.black_text && !cell.text_runs.is_empty() {
                        if let Some(original) = &cell.string {
                            let runs = adjusted_text_runs(original, &text, &cell.text_runs);
                            value["textFormatRuns"] = Value::Array(runs);
                        }
                    }
                    match run.as_mut() {
                        Some((start, values)) if *start + values.len() == c => values.push(value),
                        _ => {
                            flush(&mut run, &mut requests);
                            run = Some((c, vec![value]));
                        }
                    }
                }
                None => flush(&mut run, &mut requests),
            }
        }
        flush(&mut run, &mut requests);
    }
    report.value_requests = requests.len() as u32;

    // Gộp tiêu đề: chỉ hàng 1–3 được gộp, bảng từ hàng 4 không có ô gộp.
    let title_merge = |r: usize| Rect {
        r1: r,
        r2: r + 1,
        c1: 0,
        c2: col_count,
    };
    let merges = parse_merges(sheet);
    let mut kept_titles = Vec::new();
    for m in &merges {
        // Chỉ xử lý ô gộp chạm vào vùng bảng; ô gộp ngoài bảng giữ nguyên.
        if m.r1 >= last || m.c1 >= col_count {
            continue;
        }
        if m.r2 <= TITLE_ROWS && m.r1 + 1 == m.r2 && *m == title_merge(m.r1) {
            kept_titles.push(m.r1);
            continue;
        }
        report.unmerged += 1;
        requests.push(json!({"unmergeCells": {"range": grid_range(sheet_id, m.r1, m.r2, m.c1, m.c2)}}));
    }

    // Xóa hàng trống giữa bảng (từ dưới lên, gom khối liền nhau).
    let mut i = removed.len();
    while i > 0 {
        let end = removed[i - 1] + 1;
        let mut start = removed[i - 1];
        i -= 1;
        while i > 0 && removed[i - 1] + 1 == start {
            start = removed[i - 1];
            i -= 1;
        }
        requests.push(json!({"deleteDimension": {"range": {"sheetId": sheet_id,
            "dimension": "ROWS", "startIndex": start, "endIndex": end}}}));
    }

    // Cắt gọn hàng/cột trống thừa.
    if options.trim_grid {
        let rows_now = cur_rows.saturating_sub(removed.len());
        let rows_safe = (last..grid.len()).all(|r| !outside(r));
        let cols_safe = (0..grid.len()).all(|r| !outside(r));
        let mut grid_props = serde_json::Map::new();
        let mut fields = Vec::new();
        if rows_now > final_last {
            if !rows_safe {
                report.warnings.push(format!(
                    "Có dữ liệu ngoài bảng bên dưới hàng {final_last}; không cắt bớt hàng."
                ));
            } else if final_last <= frozen_rows {
                report.warnings.push("Số hàng cố định lớn hơn bảng; không cắt bớt hàng.".into());
            } else {
                report.trimmed_rows = (rows_now - final_last) as u32;
                grid_props.insert("rowCount".into(), json!(final_last));
                fields.push("gridProperties.rowCount");
            }
        }
        if cur_cols > col_count {
            if !cols_safe {
                report.warnings.push(format!(
                    "Có dữ liệu ngoài cột {}; không cắt bớt cột.",
                    if has_h { "H" } else { "G" }
                ));
            } else if col_count <= frozen_cols {
                report.warnings.push("Số cột cố định lớn hơn bảng; không cắt bớt cột.".into());
            } else {
                report.trimmed_cols = (cur_cols - col_count) as u32;
                grid_props.insert("columnCount".into(), json!(col_count));
                fields.push("gridProperties.columnCount");
            }
        }
        if !fields.is_empty() {
            requests.push(json!({"updateSheetProperties": {"properties": {"sheetId": sheet_id,
                "gridProperties": Value::Object(grid_props)}, "fields": fields.join(",")}}));
        }
    }

    // Ẩn/hiện sau khi cắt cột, chỉ trên các cột còn lại của sheet.
    let first_extra = CATALOG_COL_WIDTHS.len();
    let cols_left = cur_cols.saturating_sub(report.trimmed_cols as usize);
    if options.hide_extra_cols && cols_left > first_extra {
        if frozen_cols >= first_extra {
            // Google không cho ẩn hết các cột không cố định.
            report.warnings.push("Các cột A–G đều đang cố định; không ẩn được cột H trở đi.".into());
        } else {
            report.hidden_cols = (cols_left - first_extra) as u32;
            requests.push(json!({"updateDimensionProperties": {"range": {"sheetId": sheet_id,
                "dimension": "COLUMNS", "startIndex": first_extra, "endIndex": cols_left},
                "properties": {"hiddenByUser": true}, "fields": "hiddenByUser"}}));
        }
    } else if options.show_extra_cols && cols_left > first_extra {
        let hidden = sheet
            .pointer("/data/0/columnMetadata")
            .and_then(Value::as_array)
            .map_or(0, |cols| {
                cols.iter()
                    .take(cols_left)
                    .skip(first_extra)
                    .filter(|c| c["hiddenByUser"] == true)
                    .count()
            });
        if hidden > 0 {
            report.shown_cols = hidden as u32;
            requests.push(json!({"updateDimensionProperties": {"range": {"sheetId": sheet_id,
                "dimension": "COLUMNS", "startIndex": first_extra, "endIndex": cols_left},
                "properties": {"hiddenByUser": false}, "fields": "hiddenByUser"}}));
        }
    }

    for (idx, px) in CATALOG_COL_WIDTHS.iter().enumerate() {
        requests.push(json!({"updateDimensionProperties": {"range": {"sheetId": sheet_id,
            "dimension": "COLUMNS", "startIndex": idx, "endIndex": idx + 1},
            "properties": {"pixelSize": px}, "fields": "pixelSize"}}));
    }

    for r in 0..TITLE_ROWS {
        if kept_titles.contains(&r) {
            continue;
        }
        if (1..col_count).any(|c| at(r, c).filled()) {
            report.warnings.push(format!(
                "Hàng {} có dữ liệu ở cột B trở đi; không gộp ô tiêu đề.",
                r + 1
            ));
            continue;
        }
        report.merged_title_rows.push(r as u32 + 1);
        requests.push(json!({"mergeCells": {"range": grid_range(sheet_id, r, r + 1, 0, col_count),
            "mergeType": "MERGE_ALL"}}));
    }

    requests.push(repeat_format(
        grid_range(sheet_id, 0, HEADER_ROWS, 0, col_count),
        true,
        false,
        options,
    ));
    if final_last > HEADER_ROWS {
        // Cột A (STT) giữ số nguyên, không ép TEXT.
        requests.push(repeat_format(
            grid_range(sheet_id, HEADER_ROWS, final_last, 0, 1),
            false,
            false,
            options,
        ));
        requests.push(repeat_format(
            grid_range(sheet_id, HEADER_ROWS, final_last, 1, col_count),
            false,
            true,
            options,
        ));
    }
    requests.push(borders(grid_range(sheet_id, 0, TITLE_ROWS, 0, col_count), false));
    requests.push(borders(grid_range(sheet_id, TITLE_ROWS, final_last, 0, col_count), true));
    requests.push(json!({"autoResizeDimensions": {"dimensions": {"sheetId": sheet_id,
        "dimension": "ROWS", "startIndex": 0, "endIndex": final_last}}}));

    Ok(CatalogFormatPlan {
        report,
        requests,
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    fn s(text: &str) -> Value {
        json!({"userEnteredValue": {"stringValue": text}, "formattedValue": text})
    }
    fn n(value: f64, shown: &str) -> Value {
        json!({"userEnteredValue": {"numberValue": value}, "formattedValue": shown})
    }
    fn header() -> Vec<Value> {
        EXPECTED_HEADERS.iter().map(|h| s(h)).collect()
    }
    fn sheet(rows: Vec<Vec<Value>>, grid: Value, merges: Value) -> Value {
        let row_data: Vec<Value> = rows.into_iter().map(|v| json!({"values": v})).collect();
        json!({"properties": {"sheetId": 7, "title": "12-34", "gridProperties": grid},
               "merges": merges, "data": [{"rowData": row_data}]})
    }
    fn base_rows() -> Vec<Vec<Value>> {
        vec![
            vec![s("MỤC LỤC VĂN BẢN, TÀI LIỆU")],
            vec![s("Số, ký hiệu hồ sơ: 12")],
            vec![s("Năm: 2008")],
            header(),
        ]
    }

    #[test]
    fn serial_dates_convert_to_day_month_year() {
        assert_eq!(serial_to_date(39449.0), (2, 1, 2008));
        assert_eq!(serial_to_date(46054.0), (1, 2, 2026));
        assert_eq!(serial_to_date(25569.0), (1, 1, 1970));
    }

    #[test]
    fn recovers_hidden_numbers_as_text_and_pads_dates() {
        let c = parse_cell(&n(39449.0, "2/1/2008"));
        assert_eq!(recover_text(2, &c).as_deref(), Some("02/01/2008"));
        let c = parse_cell(&n(39449.0, ""));
        assert_eq!(recover_text(2, &c).as_deref(), Some("02/01/2008"));
        let f = parse_cell(&n(46054.0, "01/02/2026"));
        assert_eq!(recover_text(5, &f).as_deref(), Some("1-2"));
        let f = parse_cell(&n(46054.0, "46054"));
        assert_eq!(recover_text(5, &f).as_deref(), Some("1-2"));
        let one = parse_cell(&n(1.0, "01"));
        assert_eq!(recover_text(5, &one).as_deref(), Some("01"));
        assert_eq!(recover_text(1, &parse_cell(&n(12.0, "12"))).as_deref(), Some("12"));
        assert_eq!(recover_text(2, &parse_cell(&s("2/1/2008"))).as_deref(), Some("02/01/2008"));
        assert_eq!(recover_text(2, &parse_cell(&s("02/01/2008"))), None);
        assert_eq!(recover_text(3, &parse_cell(&s("  Quyết định "))).as_deref(), Some("Quyết định"));
        let formula = json!({"userEnteredValue": {"formulaValue": "=A1"}, "formattedValue": "1"});
        assert_eq!(recover_text(1, &parse_cell(&formula)), None);
    }

    #[test]
    fn rejects_sheets_that_are_not_catalog_tables() {
        let bad = sheet(vec![vec![s("x")]], json!({"rowCount": 10, "columnCount": 8}), json!([]));
        assert!(plan_catalog_format(&bad, CatalogFormatOptions::default()).is_err());
    }

    #[test]
    fn plans_full_standard_format_with_trim_merges_and_text_lock() {
        let mut rows = base_rows();
        rows.push(vec![n(1.0, "1"), s("12/QĐ"), n(39449.0, "02/01/2008"), s("Quyết định"), s("UBND"), n(46054.0, "01/02/2026"), s("")]);
        rows.push(vec![n(2.0, "2")]); // only STT: removed
        rows.push(vec![n(3.0, "3"), s("13/QĐ"), s("03/01/2008"), s("Tờ trình"), s("UBND"), s("3"), s("")]);
        rows.push(vec![n(4.0, "4")]); // trailing STT-only row: trimmed
        let sh = sheet(
            rows,
            json!({"rowCount": 1000, "columnCount": 26, "frozenRowCount": 4}),
            json!([{"startRowIndex": 0, "endRowIndex": 1, "startColumnIndex": 0, "endColumnIndex": 7},
                   {"startRowIndex": 4, "endRowIndex": 5, "startColumnIndex": 3, "endColumnIndex": 5}]),
        );
        let plan = plan_catalog_format(&sh, CatalogFormatOptions::default()).unwrap();
        let r = &plan.report;
        assert_eq!(r.column_count, 7);
        assert_eq!(r.removed_rows, vec![6]);
        assert_eq!(r.last_row, 6);
        assert_eq!(r.data_rows, 2);
        assert_eq!(r.trimmed_rows, 1000 - 1 - 6);
        assert_eq!(r.trimmed_cols, 19);
        assert_eq!(r.merged_title_rows, vec![2, 3]);
        assert_eq!(r.unmerged, 1);
        assert_eq!(r.fixed_cells, vec!["C5", "F5"]);
        assert!(r.warnings.is_empty(), "{:?}", r.warnings);
        assert_eq!(
            plan.requests[0],
            json!({"updateCells": {"range": {"sheetId": 7, "startRowIndex": 4, "endRowIndex": 5, "startColumnIndex": 2, "endColumnIndex": 3},
                "rows": [{"values": [{"userEnteredValue": {"stringValue": "02/01/2008"}}]}], "fields": "userEnteredValue"}})
        );
        assert_eq!(plan.requests[1]["updateCells"]["rows"][0]["values"][0]["userEnteredValue"]["stringValue"], "1-2");
        assert_eq!(r.value_requests, 2);

        let kinds: Vec<&str> = plan
            .requests
            .iter()
            .map(|q| q.as_object().unwrap().keys().next().unwrap().as_str())
            .collect();
        assert_eq!(kinds[0], "updateCells");
        assert_eq!(kinds[1], "updateCells");
        assert_eq!(kinds[2], "unmergeCells");
        assert_eq!(kinds[3], "deleteDimension");
        assert_eq!(kinds[4], "updateSheetProperties");
        assert_eq!(kinds.last(), Some(&"autoResizeDimensions"));
        assert_eq!(plan.requests[3]["deleteDimension"]["range"]["startIndex"], 5);
        let widths: Vec<u64> = plan
            .requests
            .iter()
            .filter_map(|q| q.pointer("/updateDimensionProperties/properties/pixelSize"))
            .filter_map(Value::as_u64)
            .collect();
        assert_eq!(widths, vec![46, 140, 100, 310, 110, 75, 70]);
        let text_lock = plan
            .requests
            .iter()
            .find(|q| q.pointer("/repeatCell/cell/userEnteredFormat/numberFormat").is_some())
            .unwrap();
        assert_eq!(text_lock["repeatCell"]["range"]["startColumnIndex"], 1);
        assert_eq!(text_lock["repeatCell"]["range"]["endRowIndex"], 6);
        let solid = plan
            .requests
            .iter()
            .filter_map(|q| q.get("updateBorders"))
            .find(|b| b["top"]["style"] == "SOLID")
            .unwrap();
        assert_eq!(solid["range"]["startRowIndex"], 3);
        assert_eq!(solid["range"]["endRowIndex"], 6);

        let repeat_cells: Vec<&Value> = plan
            .requests
            .iter()
            .filter_map(|q| q.get("repeatCell"))
            .collect();
        assert_eq!(repeat_cells.len(), 3);
        for rc in repeat_cells {
            assert_eq!(rc["cell"]["userEnteredFormat"]["textFormat"]["foregroundColor"], black());
            assert_eq!(
                rc["cell"]["userEnteredFormat"]["textFormat"]["foregroundColorStyle"],
                json!({"rgbColor": black()})
            );
            assert_eq!(rc["cell"]["textFormatRuns"], json!([]));
            let fields_str = rc["fields"].as_str().unwrap();
            let field_list: Vec<&str> = fields_str.split(',').collect();
            assert!(field_list.contains(&"userEnteredFormat.textFormat"));
            assert!(field_list.contains(&"textFormatRuns"));
        }
    }

    #[test]
    fn hides_columns_from_h_only_when_asked() {
        let make = |with_h: bool, note: bool, grid: Value| {
            let mut rows = base_rows();
            if with_h {
                rows[3].push(s("Hồ sơ kèm theo"));
            }
            let mut row = vec![n(1.0, "1"), s("1/QĐ"), s("02/01/2008"), s("Quyết định"), s("UBND"), s("1"), s("")];
            if note {
                row.extend([s(""), s("ghi tay")]);
            }
            rows.push(row);
            sheet(rows, grid, json!([]))
        };
        let run = |sh: &Value, hide_extra_cols: bool, trim_grid: bool| {
            let options = CatalogFormatOptions { hide_extra_cols, trim_grid, ..Default::default() };
            let plan = plan_catalog_format(sh, options).unwrap();
            let ranges: Vec<(u64, u64)> = plan
                .requests
                .iter()
                .filter_map(|q| q.get("updateDimensionProperties"))
                .filter(|u| u["fields"] == "hiddenByUser")
                .map(|u| {
                    assert_eq!(u["properties"], json!({"hiddenByUser": true}));
                    (u["range"]["startIndex"].as_u64().unwrap(), u["range"]["endIndex"].as_u64().unwrap())
                })
                .collect();
            (plan.report, ranges)
        };
        let grid = json!({"rowCount": 50, "columnCount": 26});
        // Không tích: không đụng tới trạng thái ẩn/hiện.
        assert_eq!(run(&make(true, false, grid.clone()), false, true).1, vec![]);
        // Có cột H: phần thừa bị cắt, chỉ còn H để ẩn.
        let (r, ranges) = run(&make(true, false, grid.clone()), true, true);
        assert_eq!((r.trimmed_cols, r.hidden_cols, ranges), (18, 1, vec![(7, 8)]));
        // Cắt xong không còn cột H.
        let (r, ranges) = run(&make(false, false, grid.clone()), true, true);
        assert_eq!((r.trimmed_cols, r.hidden_cols, ranges), (19, 0, vec![]));
        // Không cắt được hoặc không chọn cắt: ẩn từ H tới cột cuối.
        assert_eq!(run(&make(false, true, grid.clone()), true, true).1, vec![(7, 26)]);
        assert_eq!(run(&make(false, false, grid), true, false).1, vec![(7, 26)]);
        // Cố định hết A–G thì Google từ chối ẩn phần còn lại.
        let frozen = json!({"rowCount": 50, "columnCount": 26, "frozenColumnCount": 7});
        let (r, ranges) = run(&make(false, false, frozen), true, false);
        assert_eq!((r.hidden_cols, ranges), (0, vec![]));
        assert!(r.warnings.iter().any(|w| w.contains("không ẩn được")), "{:?}", r.warnings);
        // Tên tùy chọn gửi từ giao diện.
        let options: CatalogFormatOptions = serde_json::from_value(json!({"hideExtraCols": true})).unwrap();
        assert!(options.hide_extra_cols && options.trim_grid);
    }

    #[test]
    fn shows_hidden_columns_from_h_only_when_asked() {
        let mut rows = base_rows();
        rows[3].push(s("Hồ sơ kèm theo"));
        rows.push(vec![n(1.0, "1"), s("1/QĐ"), s("02/01/2008"), s("Quyết định"), s("UBND"), s("1"), s("")]);
        let mut sh = sheet(rows, json!({"rowCount": 50, "columnCount": 10}), json!([]));
        // Cột B, H, I đang ẩn; B nằm trong bảng nên không bị đụng tới.
        let cols: Vec<Value> = (0..10)
            .map(|c| if [1, 7, 8].contains(&c) { json!({"hiddenByUser": true}) } else { json!({}) })
            .collect();
        sh["data"][0]["columnMetadata"] = json!(cols);
        let run = |sh: &Value, show_extra_cols: bool, hide_extra_cols: bool, trim_grid: bool| {
            let options = CatalogFormatOptions { show_extra_cols, hide_extra_cols, trim_grid, ..Default::default() };
            let plan = plan_catalog_format(sh, options).unwrap();
            let updates: Vec<(u64, u64, bool)> = plan
                .requests
                .iter()
                .filter_map(|q| q.get("updateDimensionProperties"))
                .filter(|u| u["fields"] == "hiddenByUser")
                .map(|u| {
                    let range = &u["range"];
                    (range["startIndex"].as_u64().unwrap(), range["endIndex"].as_u64().unwrap(),
                        u["properties"]["hiddenByUser"].as_bool().unwrap())
                })
                .collect();
            (plan.report.shown_cols, plan.report.hidden_cols, updates)
        };
        assert_eq!(run(&sh, false, false, false), (0, 0, vec![]));
        assert_eq!(run(&sh, true, false, false), (2, 0, vec![(7, 10, false)]));
        // Cột I, J trống bị cắt trước, chỉ còn H.
        assert_eq!(run(&sh, true, false, true), (1, 0, vec![(7, 8, false)]));
        // Chọn cả hai thì ẩn được ưu tiên.
        assert_eq!(run(&sh, true, true, false), (0, 3, vec![(7, 10, true)]));
        // Không có cột nào đang ẩn từ H: không cần yêu cầu nào.
        sh["data"][0]["columnMetadata"] = json!([{}, {"hiddenByUser": true}]);
        assert_eq!(run(&sh, true, false, false), (0, 0, vec![]));
        let options: CatalogFormatOptions = serde_json::from_value(json!({"showExtraCols": true})).unwrap();
        assert!(options.show_extra_cols && !options.hide_extra_cols);
    }

    #[test]
    fn clears_note_column_only_when_asked() {
        let row = |stt: f64, name: &str, note: Value| {
            vec![n(stt, "1"), s(name), s(""), s(""), s(""), s(""), note, s("H")]
        };
        let mut rows = base_rows();
        rows[3].push(s("Hồ sơ kèm theo"));
        rows.push(row(1.0, "1/QĐ", s(" bản sao ")));
        rows.push(row(2.0, "2/QĐ", n(5.0, "5")));
        rows.push(row(3.0, "3/QĐ", s("")));
        // Hàng chỉ có ghi chú, và một ghi chú nằm dưới bảng.
        let only_note = || vec![n(4.0, "4"), s(""), s(""), s(""), s(""), s(""), s("mất trang")];
        rows.push(only_note());
        rows.push(row(5.0, "5/QĐ", json!({"userEnteredValue": {"formulaValue": "=A1"}})));
        rows.push(only_note());
        let grid = json!({"rowCount": 50, "columnCount": 8});
        let sh = sheet(rows.clone(), grid.clone(), json!([]));
        let clears = |plan: &CatalogFormatPlan| -> Vec<Value> {
            plan.requests
                .iter()
                .filter_map(|q| q.get("updateCells"))
                .filter(|u| u.get("rows").is_none())
                .cloned()
                .collect()
        };

        let plan = plan_catalog_format(&sh, CatalogFormatOptions::default()).unwrap();
        assert_eq!((plan.report.cleared_notes, plan.report.last_row), (0, 10));
        assert!(clears(&plan).is_empty());
        assert_eq!(plan.report.fixed_cells, vec!["G5", "G6"]);

        // Tên tùy chọn gửi từ giao diện.
        let options: CatalogFormatOptions = serde_json::from_value(json!({"clearNotes": true})).unwrap();
        let plan = plan_catalog_format(&sh, options).unwrap();
        assert_eq!(plan.report.cleared_notes, 5);
        assert_eq!(plan.report.removed_rows, vec![8]);
        assert_eq!(plan.report.last_row, 8);
        assert!(plan.report.fixed_cells.is_empty());
        // Đứng đầu lô ghi (tọa độ gốc), không đụng tới tiêu đề hàng 4 và cột H.
        assert_eq!(
            plan.requests[0]["updateCells"],
            json!({"range": {"sheetId": 7, "startRowIndex": 4, "endRowIndex": 10, "startColumnIndex": 6, "endColumnIndex": 7},
                "fields": "userEnteredValue"})
        );
        assert_eq!(clears(&plan).len(), 1);

        // Cột G không phải "Ghi chú": giữ nguyên và báo lưu ý.
        rows[3][6] = s("Số tờ");
        let plan = plan_catalog_format(&sheet(rows, grid, json!([])), options).unwrap();
        assert_eq!((plan.report.cleared_notes, plan.report.last_row), (0, 10));
        assert!(clears(&plan).is_empty());
        assert!(plan.report.warnings.iter().any(|w| w.contains("không xóa nội dung cột G")));
    }

    #[test]
    fn preserves_text_colors_independently_of_white_background() {
        let defaults: CatalogFormatOptions = serde_json::from_value(json!({})).unwrap();
        assert!(defaults.black_text);
        let options = serde_json::from_value(json!({
            "blackText": false, "whiteBackground": true
        })).unwrap();
        let mut rows = base_rows();
        rows[3].push(s("Hồ sơ kèm theo"));
        rows.push(vec![n(1.0, "1"), s("01/QĐ")]);
        let sh = sheet(rows, json!({"rowCount": 5, "columnCount": 8}), json!([]));
        let plan = plan_catalog_format(&sh, options).unwrap();
        let repeats: Vec<_> = plan.requests.iter().filter_map(|q| q.get("repeatCell")).collect();
        assert_eq!(repeats.len(), 3);
        for request in &repeats {
            let format = &request["cell"]["userEnteredFormat"];
            let font = &format["textFormat"];
            let fields: Vec<_> = request["fields"].as_str().unwrap().split(',').collect();
            assert!(!fields.contains(&"userEnteredFormat.textFormat"));
            assert!(!fields.contains(&"textFormatRuns"));
            assert!(!fields.iter().any(|field| field.contains("foregroundColor")));
            assert!(request["cell"].get("textFormatRuns").is_none());
            assert!(font.get("foregroundColor").is_none());
            assert!(font.get("foregroundColorStyle").is_none());
            assert!(fields.contains(&"userEnteredFormat.textFormat.fontFamily"));
            assert_eq!(font["fontFamily"], CATALOG_FONT);
            assert!(fields.contains(&"userEnteredFormat.backgroundColorStyle"));
            assert_eq!(format["backgroundColorStyle"]["rgbColor"], json!({
                "red": 1.0, "green": 1.0, "blue": 1.0
            }));
        }
        assert_eq!(repeats[2]["range"]["endColumnIndex"], 8);
        assert_eq!(repeats[2]["cell"]["userEnteredFormat"]["numberFormat"]["type"], "TEXT");
    }

    #[test]
    fn keeps_rich_text_colors_aligned_after_padding_dates_and_trimming_unicode() {
        let red = json!({"foregroundColor": {"red": 1.0}});
        let theme = json!({"foregroundColorStyle": {"themeColor": "ACCENT2"}});
        let mut date = s("1/2/2008");
        date["textFormatRuns"] = json!([
            {"format": red}, {"startIndex": 2, "format": theme}, {"startIndex": 4, "format": {}}
        ]);
        let mut title = s(" 　📁Đỏ ");
        title["textFormatRuns"] = json!([
            {"format": red}, {"startIndex": 2, "format": theme},
            {"startIndex": 4, "format": red}, {"startIndex": 6, "format": {}}
        ]);
        let mut rows = base_rows();
        rows.push(vec![n(1.0, "1"), n(12.0, "12"), date, title]);
        let sh = sheet(rows, json!({"rowCount": 5, "columnCount": 7}), json!([]));
        let options = CatalogFormatOptions { black_text: false, ..Default::default() };
        let plan = plan_catalog_format(&sh, options).unwrap();
        let update = &plan.requests[0]["updateCells"];
        assert_eq!(update["fields"], "userEnteredValue,textFormatRuns");
        let cells = &update["rows"][0]["values"];
        assert_eq!(cells[0], json!({"userEnteredValue": {"stringValue": "12"}}));
        assert_eq!(cells[1]["userEnteredValue"]["stringValue"], "01/02/2008");
        assert_eq!(cells[1]["textFormatRuns"], json!([
            {"startIndex": 0, "format": red}, {"startIndex": 3, "format": theme},
            {"startIndex": 6, "format": {}}
        ]));
        assert_eq!(cells[2]["userEnteredValue"]["stringValue"], "📁Đỏ");
        assert_eq!(cells[2]["textFormatRuns"], json!([
            {"startIndex": 0, "format": theme}, {"startIndex": 2, "format": red}
        ]));

        let black = plan_catalog_format(&sh, CatalogFormatOptions::default()).unwrap();
        let update = &black.requests[0]["updateCells"];
        assert_eq!(update["fields"], "userEnteredValue");
        assert!(update["rows"][0]["values"][1].get("textFormatRuns").is_none());
    }

    #[test]
    fn keeps_outside_data_and_column_h() {
        let mut rows = base_rows();
        rows[3].push(s("Hồ sơ kèm theo"));
        rows.push(vec![n(1.0, "1"), s("1/GKS"), s("02/01/2008"), s("Giấy khai sinh"), s("UBND"), s("1"), s(""), n(2.0, "2")]);
        rows.push(vec![s(""), s(""), s(""), s(""), s(""), s(""), s(""), s(""), s("ghi tay")]);
        let sh = sheet(rows, json!({"rowCount": 50, "columnCount": 10}), json!([]));
        let plan = plan_catalog_format(&sh, CatalogFormatOptions::default()).unwrap();
        let r = &plan.report;
        assert_eq!(r.column_count, 8);
        assert_eq!(r.last_row, 5);
        assert_eq!(r.trimmed_rows, 0);
        assert_eq!(r.trimmed_cols, 0);
        assert_eq!(r.fixed_cells, vec!["H5"]);
        assert_eq!(r.warnings.len(), 2, "{:?}", r.warnings);
        assert!(plan.requests.iter().all(|q| q.get("updateSheetProperties").is_none()));
    }
}
