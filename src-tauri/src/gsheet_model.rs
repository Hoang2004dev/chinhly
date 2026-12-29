use serde::{Deserialize, Serialize};
use serde_json::{json, Map, Value};
use std::collections::{BTreeMap, HashMap};

pub const MAX_ROWS: u32 = 100_000;
pub const MAX_COLS: u32 = 512;

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ParsedSheetLink {
    pub spreadsheet_id: String,
    pub gid: Option<i64>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SheetTabInfo {
    pub id: String,
    pub name: String,
    pub color: String,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct GSheetInfo {
    pub spreadsheet_id: String,
    pub name: String,
    pub active: String,
    pub read_only: bool,
    pub struct_locked: bool,
    pub live_sync: bool,
    pub sheets: Vec<SheetTabInfo>,
}

#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct GSheetCellStyle {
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
    pub wrap_mode: Option<String>,
    #[serde(default, skip_serializing_if = "BTreeMap::is_empty")]
    pub borders: BTreeMap<String, GSheetBorder>,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct GSheetBorder {
    pub style: String,
    pub color: String,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct GSheetCommentAuthor {
    #[serde(default, skip_serializing_if = "String::is_empty")]
    pub display_name: String,
    #[serde(default)]
    pub me: bool,
    #[serde(default)]
    pub anonymous: bool,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct GSheetCommentPost {
    pub post_id: String,
    #[serde(default)]
    pub content: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub create_time: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub update_time: Option<String>,
    #[serde(default)]
    pub deleted: bool,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub comment_action: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub author: Option<GSheetCommentAuthor>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct GSheetCommentThread {
    pub comment_id: String,
    pub anchor_id: String,
    pub status: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub plain_text_quote: Option<String>,
    pub head_post: GSheetCommentPost,
    #[serde(default)]
    pub replies: Vec<GSheetCommentPost>,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct GSheetCell {
    pub raw: String,
    pub text: String,
    pub formula: bool,
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub date_value: bool,
    /// Text that Google would read as a number, date or formula if written back unquoted.
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub text_value: bool,
    #[serde(default, skip_serializing_if = "is_empty_style")]
    pub style: GSheetCellStyle,
    #[serde(default, skip_serializing_if = "Map::is_empty")]
    pub entered_format: Map<String, Value>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub note: Option<String>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub comments: Vec<GSheetCommentThread>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct GSheetMerge {
    pub r1: u32,
    pub c1: u32,
    pub r2: u32,
    pub c2: u32,
}

fn is_empty_style(s: &GSheetCellStyle) -> bool {
    s.font.is_none()
        && s.size.is_none()
        && s.bold.is_none()
        && s.italic.is_none()
        && s.underline.is_none()
        && s.color.is_none()
        && s.fill.is_none()
        && s.align.is_none()
        && s.valign.is_none()
        && s.wrap.is_none()
        && s.wrap_mode.is_none()
        && s.borders.is_empty()
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct GSheetData {
    pub id: String,
    pub name: String,
    pub max_row: u32,
    pub max_col: u32,
    pub grid_rows: u32,
    pub grid_cols: u32,
    pub default_style: GSheetCellStyle,
    #[serde(default)]
    pub hide_gridlines: bool,
    pub cells: HashMap<String, GSheetCell>,
    pub widths: HashMap<u32, u32>,
    pub heights: HashMap<u32, u32>,
    pub pixel_widths: HashMap<u32, u32>,
    pub pixel_heights: HashMap<u32, u32>,
    pub merges: Vec<GSheetMerge>,
    pub protected: bool,
    pub color: String,
    pub truncated: bool,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct PollCell {
    pub raw: String,
    pub text: String,
    pub formula: bool,
}

#[cfg_attr(not(feature = "desktop"), allow(dead_code))]
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct CellUpdate {
    pub r: u32,
    pub c: u32,
    pub value: String,
}

fn is_valid_sheet_id(id: &str) -> bool {
    id.len() >= 15
        && id.len() <= 128
        && id
            .bytes()
            .all(|b| b.is_ascii_alphanumeric() || b == b'_' || b == b'-')
}

fn extract_gid_from_fragment_or_query(s: &str) -> Option<i64> {
    // Prefer #gid= over ?gid= when both exist.
    if let Some((_, frag)) = s.split_once('#') {
        for part in frag.split('&') {
            if let Some(val) = part.strip_prefix("gid=") {
                let digits: String = val
                    .chars()
                    .take_while(|c| c.is_ascii_digit() || *c == '-')
                    .collect();
                if let Ok(n) = digits.parse::<i64>() {
                    return Some(n);
                }
            }
        }
    }
    for part in s.split(['&', '#', '?']) {
        if let Some(val) = part.strip_prefix("gid=") {
            let digits: String = val
                .chars()
                .take_while(|c| c.is_ascii_digit() || *c == '-')
                .collect();
            if let Ok(n) = digits.parse::<i64>() {
                return Some(n);
            }
        }
    }
    None
}

pub fn parse_sheet_url(input: &str) -> Result<ParsedSheetLink, String> {
    let trimmed = input.trim();
    if trimmed.is_empty() {
        return Err("Hãy dán đường link hoặc mã Google Sheet.".into());
    }

    if !trimmed.contains("://") && !trimmed.contains('/') {
        if is_valid_sheet_id(trimmed) {
            return Ok(ParsedSheetLink {
                spreadsheet_id: trimmed.to_string(),
                gid: None,
            });
        }
        return Err("Đường link Google Sheet không hợp lệ.".into());
    }

    let lower = trimmed.to_ascii_lowercase();
    if !lower.contains("docs.google.com/spreadsheets") {
        return Err("Đường link không phải Google Sheets (docs.google.com/spreadsheets).".into());
    }

    let Some(sp_pos) = lower.find("/spreadsheets/") else {
        return Err("Không tìm thấy mã bảng tính trong đường link Google Sheet.".into());
    };
    let after_sp = &trimmed[sp_pos + "/spreadsheets/".len()..];
    let after_sp_lower = after_sp.to_ascii_lowercase();
    let Some(d_pos) = after_sp_lower.find("d/").filter(|&idx| idx == 0 || after_sp.as_bytes()[idx - 1] == b'/') else {
        return Err("Không tìm thấy mã bảng tính trong đường link Google Sheet.".into());
    };
    let rest = &after_sp[d_pos + 2..];
    let id_part = rest
        .split(['/', '?', '#'])
        .next()
        .unwrap_or_default();

    if !is_valid_sheet_id(id_part) {
        return Err("Mã Google Sheet trong đường link không hợp lệ.".into());
    }

    let gid = extract_gid_from_fragment_or_query(rest);
    Ok(ParsedSheetLink {
        spreadsheet_id: id_part.to_string(),
        gid,
    })
}

pub fn col_to_letters(mut col: u32) -> String {
    if col == 0 {
        return String::new();
    }
    let mut chars = Vec::new();
    while col > 0 {
        let rem = ((col - 1) % 26) as u8;
        chars.push((b'A' + rem) as char);
        col = (col - 1) / 26;
    }
    chars.into_iter().rev().collect()
}

pub fn a1_cell(r: u32, c: u32) -> String {
    format!("{}{}", col_to_letters(c), r)
}

pub fn quote_sheet_title(sheet_title: &str) -> String {
    format!("'{}'", sheet_title.replace('\'', "''"))
}

pub fn a1_sheet_cell(sheet_title: &str, r: u32, c: u32) -> String {
    format!("{}!{}", quote_sheet_title(sheet_title), a1_cell(r, c))
}

fn rgb_to_hex(color_obj: Option<&Value>) -> Option<String> {
    let obj = color_obj?.as_object()?;
    // Google omits zero-valued RGB channels; an empty color object represents black.
    let r = (obj.get("red").and_then(Value::as_f64).unwrap_or(0.0).clamp(0.0, 1.0) * 255.0).round() as u8;
    let g = (obj.get("green").and_then(Value::as_f64).unwrap_or(0.0).clamp(0.0, 1.0) * 255.0).round() as u8;
    let b = (obj.get("blue").and_then(Value::as_f64).unwrap_or(0.0).clamp(0.0, 1.0) * 255.0).round() as u8;
    Some(format!("#{r:02X}{g:02X}{b:02X}"))
}

fn theme_palette(spreadsheet: &Value) -> HashMap<&str, String> {
    let mut palette = HashMap::new();
    if let Some(colors) = spreadsheet.pointer("/properties/spreadsheetTheme/themeColors").and_then(Value::as_array) {
        for pair in colors {
            if let (Some(name), Some(rgb)) = (pair["colorType"].as_str(), rgb_to_hex(pair.pointer("/color/rgbColor"))) {
                palette.insert(name, rgb);
            }
        }
    }
    palette
}

fn display_color(scope: &Value, style_key: &str, legacy_key: &str, palette: &HashMap<&str, String>) -> Option<String> {
    let style = &scope[style_key];
    rgb_to_hex(style.get("rgbColor"))
        .or_else(|| palette.get(style.get("themeColor")?.as_str()?).cloned())
        .or_else(|| rgb_to_hex(scope.get(legacy_key)))
}

fn tab_color_hex(props: &Value, palette: &HashMap<&str, String>) -> String {
    display_color(props, "tabColorStyle", "tabColor", palette).unwrap_or_default()
}

/// Mọi tab (kể cả tab ẩn) theo đúng thứ tự trong Google Sheets, dùng cho In 2 mặt.
#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct PrintTabInfo {
    pub id: String,
    pub name: String,
    pub color: String,
    pub hidden: bool,
    pub index: u64,
}

/// Thông tin tối giản của mỗi tab để kiểm tra trùng tên nhanh (không tải theme/màu/grid).
#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct TabNameInfo {
    pub id: String,
    pub name: String,
    pub hidden: bool,
}

pub fn map_tab_names(json: &Value) -> Vec<TabNameInfo> {
    json.get("sheets")
        .and_then(Value::as_array)
        .into_iter()
        .flatten()
        .filter_map(|s| s.get("properties"))
        .map(|props| TabNameInfo {
            id: props.get("sheetId").and_then(Value::as_i64).unwrap_or(0).to_string(),
            name: props.get("title").and_then(Value::as_str).unwrap_or("Sheet").to_string(),
            hidden: props.get("hidden").and_then(Value::as_bool).unwrap_or(false),
        })
        .collect()
}

pub fn map_print_tabs(json: &Value) -> Vec<PrintTabInfo> {
    let palette = theme_palette(json);
    let mut tabs: Vec<PrintTabInfo> = json
        .get("sheets")
        .and_then(Value::as_array)
        .into_iter()
        .flatten()
        .filter_map(|s| s.get("properties"))
        .map(|props| PrintTabInfo {
            id: props.get("sheetId").and_then(Value::as_i64).unwrap_or(0).to_string(),
            name: props.get("title").and_then(Value::as_str).unwrap_or("Sheet").to_string(),
            color: tab_color_hex(props, &palette),
            hidden: props.get("hidden").and_then(Value::as_bool).unwrap_or(false),
            index: props.get("index").and_then(Value::as_u64).unwrap_or(0),
        })
        .collect();
    tabs.sort_by_key(|t| t.index);
    tabs
}

/// Tab đã xuất PDF và màu tab ghi nhận lúc xuất.
#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct TabColorExpectation {
    pub id: String,
    pub name: String,
    pub color: String,
}

#[derive(Debug, Default, Serialize, PartialEq, Eq)]
#[serde(rename_all = "camelCase")]
pub struct TabColorResult {
    pub cleared: Vec<String>,
    pub kept: Vec<String>,
    pub skipped: Vec<String>,
}

#[derive(Debug, Default, Serialize, PartialEq, Eq)]
#[serde(rename_all = "camelCase")]
pub struct BatchTabColorResult {
    pub updated: Vec<String>,
    pub unchanged: Vec<String>,
    pub kept: Vec<String>,
    pub skipped: Vec<String>,
}

fn validate_hex_color(color: &str) -> Result<(), String> {
    if color.is_empty() {
        return Ok(());
    }
    let b = color.as_bytes();
    if b.len() != 7 || b[0] != b'#' || !b[1..].iter().all(u8::is_ascii_hexdigit) {
        return Err("Màu tab không hợp lệ.".into());
    }
    Ok(())
}

fn build_tab_color_request(sheet_id: i64, target_color: &str) -> Value {
    if target_color.is_empty() {
        return serde_json::json!({
            "updateSheetProperties": {
                "properties": {"sheetId": sheet_id},
                "fields": "tabColorStyle,tabColor"
            }
        });
    }
    let channel = |start| u8::from_str_radix(&target_color[start..start + 2], 16).unwrap() as f64 / 255.0;
    serde_json::json!({
        "updateSheetProperties": {
            "properties": {
                "sheetId": sheet_id,
                "tabColorStyle": {
                    "rgbColor": {
                        "red": channel(1),
                        "green": channel(3),
                        "blue": channel(5)
                    }
                }
            },
            "fields": "tabColorStyle"
        }
    })
}

/// Đổi màu đồng loạt các tab khớp đúng tên và màu kỳ vọng lúc chọn.
/// `target_color` rỗng để bỏ màu tab, hoặc mã hex `#RRGGBB` để đặt màu mới.
pub fn plan_batch_tab_colors(
    json: &Value,
    items: &[TabColorExpectation],
    target_color: &str,
) -> Result<(Vec<Value>, BatchTabColorResult), String> {
    let target = target_color.trim();
    validate_hex_color(target)?;
    let current = map_print_tabs(json);
    let mut result = BatchTabColorResult::default();
    let mut requests = Vec::new();
    let mut seen = std::collections::HashSet::new();
    for item in items {
        if !seen.insert(item.id.as_str()) {
            continue;
        }
        let Some(tab) = current.iter().find(|t| t.id == item.id && t.name == item.name) else {
            result.skipped.push(item.name.clone());
            continue;
        };
        if !tab.color.eq_ignore_ascii_case(item.color.trim()) {
            result.kept.push(item.name.clone());
            continue;
        }
        if tab.color.eq_ignore_ascii_case(target) {
            result.unchanged.push(item.name.clone());
            continue;
        }
        let Ok(sheet_id) = tab.id.parse::<i64>() else {
            result.skipped.push(item.name.clone());
            continue;
        };
        requests.push(build_tab_color_request(sheet_id, target));
        result.updated.push(item.name.clone());
    }
    Ok((requests, result))
}

/// Chỉ xóa màu tab khi tab còn đúng tên và vẫn giữ đúng màu lúc xuất PDF.
pub fn plan_clear_tab_colors(json: &Value, items: &[TabColorExpectation]) -> (Vec<Value>, TabColorResult) {
    let current = map_print_tabs(json);
    let mut result = TabColorResult::default();
    let mut requests = Vec::new();
    let mut seen = std::collections::HashSet::new();
    for item in items {
        if !seen.insert(item.id.as_str()) {
            continue;
        }
        let Some(tab) = current.iter().find(|t| t.id == item.id && t.name == item.name) else {
            result.skipped.push(item.name.clone());
            continue;
        };
        if item.color.is_empty() || !tab.color.eq_ignore_ascii_case(&item.color) {
            result.kept.push(item.name.clone());
            continue;
        }
        let Ok(sheet_id) = tab.id.parse::<i64>() else {
            result.skipped.push(item.name.clone());
            continue;
        };
        requests.push(serde_json::json!({"updateSheetProperties": {"properties": {"sheetId": sheet_id}, "fields": "tabColorStyle,tabColor"}}));
        result.cleared.push(item.name.clone());
    }
    (requests, result)
}

fn collect_visible_tabs(raw_sheets: &[Value], palette: &HashMap<&str, String>) -> Vec<SheetTabInfo> {
    let mut sheets = Vec::new();
    for s in raw_sheets {
        let Some(props) = s.get("properties") else {
            continue;
        };
        if props.get("hidden").and_then(Value::as_bool).unwrap_or(false) {
            continue;
        }
        let sheet_id = props.get("sheetId").and_then(Value::as_i64).unwrap_or(0);
        let title = props
            .get("title")
            .and_then(Value::as_str)
            .unwrap_or("Sheet")
            .to_string();
        sheets.push(SheetTabInfo {
            id: sheet_id.to_string(),
            name: title,
            color: tab_color_hex(props, palette),
        });
    }
    sheets
}

pub fn map_spreadsheet_info(json: &Value, requested_gid: Option<i64>) -> Result<GSheetInfo, String> {
    let spreadsheet_id = json
        .get("spreadsheetId")
        .and_then(Value::as_str)
        .filter(|s| !s.is_empty())
        .ok_or_else(|| "Phản hồi Google Sheets thiếu spreadsheetId.".to_string())?
        .to_string();

    let name = json
        .pointer("/properties/title")
        .and_then(Value::as_str)
        .unwrap_or("Google Sheet")
        .to_string();

    let raw_sheets = json
        .get("sheets")
        .and_then(Value::as_array)
        .ok_or_else(|| "Google Sheet không có danh sách sheet.".to_string())?;

    let palette = theme_palette(json);
    let sheets = collect_visible_tabs(raw_sheets, &palette);

    if sheets.is_empty() {
        return Err("Google Sheet không có tab hiển thị nào.".into());
    }

    let active = requested_gid
        .map(|g| g.to_string())
        .filter(|gid_str| sheets.iter().any(|s| s.id == *gid_str))
        .unwrap_or_else(|| sheets[0].id.clone());

    Ok(GSheetInfo {
        spreadsheet_id,
        name,
        active,
        read_only: false,
        struct_locked: true,
        live_sync: true,
        sheets,
    })
}

pub(crate) fn extended_value_to_raw(ev: &Value) -> Option<String> {
    if let Some(f) = ev.get("formulaValue").and_then(Value::as_str) {
        return Some(f.to_string());
    }
    if let Some(s) = ev.get("stringValue").and_then(Value::as_str) {
        return Some(s.to_string());
    }
    if let Some(n) = ev.get("numberValue").and_then(Value::as_f64) {
        if n.fract() == 0.0 && n.abs() < 1e15 {
            return Some(format!("{}", n as i64));
        }
        return Some(n.to_string());
    }
    if let Some(b) = ev.get("boolValue").and_then(Value::as_bool) {
        return Some(if b { "TRUE" } else { "FALSE" }.to_string());
    }
    None
}

fn wrap_mode(fmt: &Value) -> Option<&'static str> {
    match fmt.get("wrapStrategy").and_then(Value::as_str)? {
        "WRAP" => Some("wrap"),
        "LEGACY_WRAP" => Some("legacyWrap"),
        "CLIP" => Some("clip"),
        "OVERFLOW_CELL" => Some("overflow"),
        _ => None,
    }
}

// Undo must preserve inheritance, theme colors and explicit false settings.
// The effective style used to draw a cell cannot distinguish them.
fn entered_format(fmt: Option<&Value>) -> Map<String, Value> {
    let mut result = Map::new();
    let Some(fmt) = fmt else { return result; };
    for (path, key) in [
        ("/textFormat/fontFamily", "font"), ("/textFormat/fontSize", "size"),
        ("/textFormat/bold", "bold"), ("/textFormat/italic", "italic"),
        ("/textFormat/underline", "underline"),
    ] {
        if let Some(value) = fmt.pointer(path) {
            result.insert(key.into(), value.clone());
        }
    }
    for (key, scope, legacy_key, style_key) in [
        ("fill", Some(fmt), "backgroundColor", "backgroundColorStyle"),
        ("color", fmt.get("textFormat"), "foregroundColor", "foregroundColorStyle"),
    ] {
        let Some(scope) = scope else { continue; };
        let style = scope.get(style_key);
        if let Some(legacy) = scope.get(legacy_key) {
            let mut value = json!({"legacyColor":legacy});
            if let Some(style) = style { value["colorStyle"] = style.clone(); }
            result.insert(key.into(), value);
        } else if let Some(style) = style {
            result.insert(key.into(), style.clone());
        }
    }
    if let Some(v) = fmt.get("horizontalAlignment").and_then(Value::as_str) {
        result.insert("align".into(), json!(v.to_ascii_lowercase()));
    }
    if let Some(v) = fmt.get("verticalAlignment").and_then(Value::as_str) {
        result.insert("valign".into(), if v == "MIDDLE" { json!("center") } else { json!(v.to_ascii_lowercase()) });
    }
    if let Some(v) = wrap_mode(fmt) {
        result.insert("wrapMode".into(), json!(v));
    }
    result
}

fn map_cell_style(fmt: Option<&Value>, palette: &HashMap<&str, String>) -> GSheetCellStyle {
    let Some(fmt) = fmt else {
        return GSheetCellStyle::default();
    };
    let tf = fmt.get("textFormat");
    let align = fmt
        .get("horizontalAlignment")
        .and_then(Value::as_str)
        .and_then(|a| match a {
            "LEFT" => Some("left".to_string()),
            "CENTER" => Some("center".to_string()),
            "RIGHT" => Some("right".to_string()),
            _ => None,
        });
    let valign = fmt
        .get("verticalAlignment")
        .and_then(Value::as_str)
        .and_then(|v| match v {
            "TOP" => Some("top".to_string()),
            "MIDDLE" => Some("center".to_string()),
            "BOTTOM" => Some("bottom".to_string()),
            _ => None,
        });
    let wrap_mode = wrap_mode(fmt).map(|v| if v == "legacyWrap" { "wrap" } else { v });
    let wrap = wrap_mode.map(|mode| mode == "wrap");

    let fill = display_color(fmt, "backgroundColorStyle", "backgroundColor", palette);
    let color = tf.and_then(|t| display_color(t, "foregroundColorStyle", "foregroundColor", palette));
    let mut borders = BTreeMap::new();
    if let Some(edges) = fmt.get("borders") {
        for side in ["top", "right", "bottom", "left"] {
            let border = &edges[side];
            let Some(style) = border["style"].as_str() else { continue };
            if matches!(style, "SOLID" | "SOLID_MEDIUM" | "SOLID_THICK" | "DOTTED" | "DASHED" | "DOUBLE") {
                let color = display_color(border, "colorStyle", "color", palette)
                    .unwrap_or_else(|| "#000000".into());
                borders.insert(side.into(), GSheetBorder { style: style.into(), color });
            }
        }
    }

    GSheetCellStyle {
        font: tf
            .and_then(|t| t.get("fontFamily"))
            .and_then(Value::as_str)
            .map(ToOwned::to_owned),
        size: tf.and_then(|t| t.get("fontSize")).and_then(Value::as_f64),
        bold: tf.and_then(|t| t.get("bold")).and_then(Value::as_bool),
        italic: tf.and_then(|t| t.get("italic")).and_then(Value::as_bool),
        underline: tf.and_then(|t| t.get("underline")).and_then(Value::as_bool),
        color,
        fill,
        align,
        valign,
        wrap,
        wrap_mode: wrap_mode.map(ToOwned::to_owned),
        borders,
    }
}

fn map_comment_post(val: &Value) -> Option<GSheetCommentPost> {
    let post_id = val.get("postId").and_then(Value::as_str)?.to_string();
    let author = val.get("author").and_then(Value::as_object).map(|obj| GSheetCommentAuthor {
        display_name: obj.get("displayName").and_then(Value::as_str).unwrap_or("").to_string(),
        me: obj.get("me").and_then(Value::as_bool).unwrap_or(false),
        anonymous: obj.get("anonymous").and_then(Value::as_bool).unwrap_or(false),
    });
    Some(GSheetCommentPost {
        post_id,
        content: val.get("content").and_then(Value::as_str).unwrap_or("").to_string(),
        create_time: val.get("createTime").and_then(Value::as_str).map(ToOwned::to_owned),
        update_time: val.get("updateTime").and_then(Value::as_str).map(ToOwned::to_owned),
        deleted: val.get("deleted").and_then(Value::as_bool).unwrap_or(false),
        comment_action: val.get("commentAction").and_then(Value::as_str).map(ToOwned::to_owned),
        author,
    })
}

fn map_comment_thread(val: &Value) -> Option<GSheetCommentThread> {
    let comment_id = val.get("commentId").and_then(Value::as_str)?.to_string();
    let anchor_id = val.get("anchorId").and_then(Value::as_str).unwrap_or("").to_string();
    let head_post = val.get("headPost").and_then(map_comment_post)?;
    let replies = val
        .get("replies")
        .and_then(Value::as_array)
        .map(|arr| arr.iter().filter_map(map_comment_post).collect())
        .unwrap_or_default();
    Some(GSheetCommentThread {
        comment_id,
        anchor_id,
        status: val.get("status").and_then(Value::as_str).unwrap_or("OPEN").to_string(),
        plain_text_quote: val.get("plainTextQuote").and_then(Value::as_str).map(ToOwned::to_owned),
        head_post,
        replies,
    })
}

fn is_ambiguous_text(cell: &Value) -> bool {
    // Plain-text cells are never parsed, so they need no quote.
    if cell.pointer("/effectiveFormat/numberFormat/type").and_then(Value::as_str) == Some("TEXT") {
        return false;
    }
    cell.pointer("/userEnteredValue/stringValue")
        .and_then(Value::as_str)
        .is_some_and(|s| {
            let s = s.trim();
            s.starts_with(['+', '-'])
                || s.chars().any(|c| c.is_ascii_digit())
                || s.eq_ignore_ascii_case("true")
                || s.eq_ignore_ascii_case("false")
        })
}

pub fn map_grid_sheet(json: &Value, sheet_id: &str) -> Result<GSheetData, String> {
    let raw_sheets = json
        .get("sheets")
        .and_then(Value::as_array)
        .ok_or_else(|| "Phản hồi Google Sheets không có dữ liệu sheet.".to_string())?;

    let sheet = raw_sheets
        .iter()
        .find(|s| {
            s.pointer("/properties/sheetId").and_then(Value::as_i64).unwrap_or(0).to_string() == sheet_id
        })
        .ok_or_else(|| "Không tìm thấy sheet yêu cầu trong Google Sheet.".to_string())?;

    let props = sheet.get("properties").unwrap_or(&Value::Null);
    let id = props
        .get("sheetId")
        .and_then(Value::as_i64)
        .map(|v| v.to_string())
        .unwrap_or_else(|| sheet_id.to_string());
    let name = props
        .get("title")
        .and_then(Value::as_str)
        .unwrap_or("Sheet")
        .to_string();
    let palette = theme_palette(json);
    let color = tab_color_hex(props, &palette);
    let mut default_style = map_cell_style(json.pointer("/properties/defaultFormat"), &palette);
    if default_style.font.is_none() {
        default_style.font = json.pointer("/properties/spreadsheetTheme/primaryFontFamily").and_then(Value::as_str).map(str::to_owned);
    }

    let grid_rows = props
        .pointer("/gridProperties/rowCount")
        .and_then(Value::as_u64)
        .unwrap_or(1) as u32;
    let grid_cols = props
        .pointer("/gridProperties/columnCount")
        .and_then(Value::as_u64)
        .unwrap_or(1) as u32;

    let mut truncated = grid_rows > MAX_ROWS || grid_cols > MAX_COLS;
    let mut max_row = grid_rows.clamp(1, MAX_ROWS);
    let mut max_col = grid_cols.clamp(1, MAX_COLS);

    let mut cells = HashMap::new();
    let mut widths = HashMap::new();
    let mut heights = HashMap::new();
    let mut pixel_widths = HashMap::new();
    let mut pixel_heights = HashMap::new();

    let mut anchor_coords: HashMap<&str, (u32, u32)> = HashMap::new();
    if let Some(anchors) = sheet.get("commentAnchors").and_then(Value::as_array) {
        for a in anchors {
            let Some(anchor_id) = a.get("anchorId").and_then(Value::as_str) else {
                continue;
            };
            let Some(range) = a.get("range") else {
                continue;
            };
            let r = range.get("startRowIndex").and_then(Value::as_u64).unwrap_or(0) as u32 + 1;
            let c = range.get("startColumnIndex").and_then(Value::as_u64).unwrap_or(0) as u32 + 1;
            if r >= 1 && c >= 1 && r <= MAX_ROWS && c <= MAX_COLS {
                anchor_coords.insert(anchor_id, (r, c));
            }
        }
    }
    let mut cell_comments: HashMap<(u32, u32), Vec<GSheetCommentThread>> = HashMap::new();
    if let Some(threads) = json.get("comments").and_then(Value::as_array) {
        for t in threads {
            let Some(anchor_id) = t.get("anchorId").and_then(Value::as_str) else {
                continue;
            };
            let Some(&coord) = anchor_coords.get(anchor_id) else {
                continue;
            };
            if let Some(thread) = map_comment_thread(t) {
                cell_comments.entry(coord).or_default().push(thread);
            }
        }
    }

    if let Some(data_arr) = sheet.get("data").and_then(Value::as_array) {
        for grid in data_arr {
            let start_row = grid.get("startRow").and_then(Value::as_u64).unwrap_or(0) as u32;
            let start_col = grid.get("startColumn").and_then(Value::as_u64).unwrap_or(0) as u32;

            if let Some(cols_meta) = grid.get("columnMetadata").and_then(Value::as_array) {
                for (idx, meta) in cols_meta.iter().enumerate() {
                    let c = start_col + idx as u32 + 1;
                    if c > MAX_COLS {
                        truncated = true;
                        break;
                    }
                    let hidden = meta.get("hiddenByUser").and_then(Value::as_bool).unwrap_or(false)
                        || meta.get("hiddenByFilter").and_then(Value::as_bool).unwrap_or(false);
                    let pixels = meta.get("pixelSize").and_then(Value::as_u64).map(|px| px as u32);
                    if let Some(px) = pixels {
                        pixel_widths.insert(c, px);
                    }
                    if hidden {
                        widths.insert(c, 0);
                    } else if let Some(px) = pixels {
                        widths.insert(c, px.clamp(1, 2000));
                    }
                }
            }

            if let Some(rows_meta) = grid.get("rowMetadata").and_then(Value::as_array) {
                for (idx, meta) in rows_meta.iter().enumerate() {
                    let r = start_row + idx as u32 + 1;
                    if r > MAX_ROWS {
                        truncated = true;
                        break;
                    }
                    let hidden = meta.get("hiddenByUser").and_then(Value::as_bool).unwrap_or(false)
                        || meta.get("hiddenByFilter").and_then(Value::as_bool).unwrap_or(false);
                    let pixels = meta.get("pixelSize").and_then(Value::as_u64).map(|px| px as u32);
                    if let Some(px) = pixels {
                        pixel_heights.insert(r, px);
                    }
                    if hidden {
                        heights.insert(r, 0);
                    } else if let Some(px) = pixels {
                        heights.insert(r, px.clamp(1, 2000));
                    }
                }
            }

            if let Some(row_data) = grid.get("rowData").and_then(Value::as_array) {
                for (r_idx, row_obj) in row_data.iter().enumerate() {
                    let r = start_row + r_idx as u32 + 1;
                    if r > MAX_ROWS {
                        truncated = true;
                        break;
                    }
                    let Some(vals) = row_obj.get("values").and_then(Value::as_array) else {
                        continue;
                    };
                    for (c_idx, cell_obj) in vals.iter().enumerate() {
                        let c = start_col + c_idx as u32 + 1;
                        if c > MAX_COLS {
                            truncated = true;
                            break;
                        }
                        let is_formula = cell_obj
                            .pointer("/userEnteredValue/formulaValue")
                            .and_then(Value::as_str)
                            .is_some();
                        let raw = cell_obj
                            .get("userEnteredValue")
                            .and_then(extended_value_to_raw);
                        let text = cell_obj
                            .get("formattedValue")
                            .and_then(Value::as_str)
                            .map(ToOwned::to_owned);
                        let style = map_cell_style(cell_obj.get("effectiveFormat"), &palette);
                        let entered_format = entered_format(cell_obj.get("userEnteredFormat"));
                        let note = cell_obj
                            .get("note")
                            .and_then(Value::as_str)
                            .filter(|s| !s.trim().is_empty())
                            .map(ToOwned::to_owned);
                        let comments = cell_comments.remove(&(r, c)).unwrap_or_default();
                        if raw.is_none()
                            && text.is_none()
                            && note.is_none()
                            && comments.is_empty()
                            && is_empty_style(&style)
                            && entered_format.is_empty()
                        {
                            continue;
                        }
                        let raw_val = raw.unwrap_or_else(|| text.clone().unwrap_or_default());
                        let text_val = text.unwrap_or_else(|| if is_formula { String::new() } else { raw_val.clone() });
                        max_row = max_row.max(r);
                        max_col = max_col.max(c);
                        cells.insert(
                            a1_cell(r, c),
                            GSheetCell {
                                raw: raw_val,
                                text: text_val,
                                formula: is_formula,
                                date_value: cell_obj.pointer("/userEnteredValue/numberValue").is_some()
                                    && cell_obj.pointer("/effectiveFormat/numberFormat/type").and_then(Value::as_str) == Some("DATE"),
                                text_value: is_ambiguous_text(cell_obj),
                                style,
                                entered_format,
                                note,
                                comments,
                            },
                        );
                    }
                }
            }
        }
    }

    for ((r, c), comments) in cell_comments {
        if comments.is_empty() {
            continue;
        }
        max_row = max_row.max(r);
        max_col = max_col.max(c);
        cells.insert(
            a1_cell(r, c),
            GSheetCell {
                raw: String::new(),
                text: String::new(),
                formula: false,
                date_value: false,
                text_value: false,
                style: GSheetCellStyle::default(),
                entered_format: Map::new(),
                note: None,
                comments,
            },
        );
    }

    let mut merges = Vec::new();
    if let Some(merge_arr) = sheet.get("merges").and_then(Value::as_array) {
        for m in merge_arr {
            let r1 = m.get("startRowIndex").and_then(Value::as_u64).unwrap_or(0) as u32 + 1;
            let r2 = m.get("endRowIndex").and_then(Value::as_u64).unwrap_or(0) as u32;
            let c1 = m.get("startColumnIndex").and_then(Value::as_u64).unwrap_or(0) as u32 + 1;
            let c2 = m.get("endColumnIndex").and_then(Value::as_u64).unwrap_or(0) as u32;
            if r1 >= 1 && c1 >= 1 && r2 >= r1 && c2 >= c1 && r2 <= MAX_ROWS && c2 <= MAX_COLS {
                merges.push(GSheetMerge { r1, c1, r2, c2 });
            }
        }
    }

    let protected = sheet
        .get("protectedRanges")
        .and_then(Value::as_array)
        .map(|ranges| {
            ranges.iter().any(|pr| {
                let warning_only = pr.get("warningOnly").and_then(Value::as_bool).unwrap_or(false);
                let can_edit = pr
                    .get("requestingUserCanEdit")
                    .and_then(Value::as_bool)
                    .unwrap_or(true);
                let has_unprotected = pr
                    .get("unprotectedRanges")
                    .and_then(Value::as_array)
                    .is_some_and(|u| !u.is_empty());
                if warning_only || can_edit || has_unprotected {
                    return false;
                }
                let range = pr.get("range");
                // Whole-sheet protection has no startRowIndex/endRowIndex/startColumnIndex/endColumnIndex.
                range.is_some_and(|r| {
                    r.get("startRowIndex").is_none()
                        && r.get("endRowIndex").is_none()
                        && r.get("startColumnIndex").is_none()
                        && r.get("endColumnIndex").is_none()
                })
            })
        })
        .unwrap_or(false);

    Ok(GSheetData {
        id,
        name,
        max_row,
        max_col,
        grid_rows,
        grid_cols,
        default_style,
        hide_gridlines: props.pointer("/gridProperties/hideGridlines").and_then(Value::as_bool).unwrap_or(false),
        cells,
        widths,
        heights,
        pixel_widths,
        pixel_heights,
        merges,
        protected,
        color,
        truncated,
    })
}

fn value_to_string(v: Option<&Value>) -> String {
    match v {
        Some(Value::String(s)) => s.clone(),
        Some(Value::Number(n)) => n.to_string(),
        Some(Value::Bool(b)) => if *b { "TRUE" } else { "FALSE" }.to_string(),
        _ => String::new(),
    }
}

pub fn map_poll_values(
    formulas: &[Vec<Value>],
    formatted: &[Vec<Value>],
) -> HashMap<String, PollCell> {
    let mut out = HashMap::new();
    let row_count = formulas.len().max(formatted.len()).min(MAX_ROWS as usize);
    for r_idx in 0..row_count {
        let f_row = formulas.get(r_idx).map(Vec::as_slice).unwrap_or(&[]);
        let t_row = formatted.get(r_idx).map(Vec::as_slice).unwrap_or(&[]);
        let col_count = f_row.len().max(t_row.len()).min(MAX_COLS as usize);
        for c_idx in 0..col_count {
            let raw = value_to_string(f_row.get(c_idx));
            let text = value_to_string(t_row.get(c_idx));
            if raw.is_empty() && text.is_empty() {
                continue;
            }
            let formula = raw.starts_with('=') && raw.len() > 1;
            let effective_raw = if raw.is_empty() { text.clone() } else { raw };
            let effective_text = if formula {
                text
            } else if text.is_empty() {
                effective_raw.clone()
            } else {
                text
            };
            out.insert(
                a1_cell((r_idx + 1) as u32, (c_idx + 1) as u32),
                PollCell {
                    raw: effective_raw,
                    text: effective_text,
                    formula,
                },
            );
        }
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::json;

    #[test]
    fn parses_standard_urls_with_gid_and_raw_ids() {
        let parsed = parse_sheet_url(
            "https://docs.google.com/spreadsheets/d/1AbC_dEf-1234567890/edit#gid=98765",
        )
        .unwrap();
        assert_eq!(parsed.spreadsheet_id, "1AbC_dEf-1234567890");
        assert_eq!(parsed.gid, Some(98765));

        let with_query = parse_sheet_url(
            "https://docs.google.com/spreadsheets/d/1AbC_dEf-1234567890/edit?usp=sharing&gid=42#gid=42",
        )
        .unwrap();
        assert_eq!(with_query.gid, Some(42));

        let raw = parse_sheet_url("1AbC_dEf-1234567890").unwrap();
        assert_eq!(raw.spreadsheet_id, "1AbC_dEf-1234567890");
        assert_eq!(raw.gid, None);

        assert!(parse_sheet_url("https://example.com/sheet").is_err());
        assert!(parse_sheet_url("   ").is_err());
    }

    #[test]
    fn formats_a1_and_escapes_sheet_titles_with_quotes_and_vietnamese() {
        assert_eq!(a1_sheet_cell("Sheet1", 1, 1), "'Sheet1'!A1");
        assert_eq!(
            a1_sheet_cell("Hồ sơ '2026' A&B", 12, 28),
            "'Hồ sơ ''2026'' A&B'!AB12"
        );
    }

    #[test]
    fn maps_spreadsheet_info_filters_hidden_and_picks_gid() {
        let payload = json!({
            "spreadsheetId": "1AbC_dEf-1234567890",
            "properties": { "title": "Mục lục 2026" },
            "sheets": [
                { "properties": { "sheetId": 10, "title": "Ẩn", "hidden": true } },
                { "properties": { "sheetId": 20, "title": "Trang 1", "tabColorStyle": { "rgbColor": { "red": 1.0, "green": 0.0, "blue": 0.0 } } } },
                { "properties": { "sheetId": 30, "title": "Trang 2" } }
            ]
        });
        let info = map_spreadsheet_info(&payload, Some(30)).unwrap();
        assert_eq!(info.name, "Mục lục 2026");
        assert!(info.live_sync);
        assert!(info.struct_locked);
        assert_eq!(info.sheets.len(), 2);
        assert_eq!(info.sheets[0].color, "#FF0000");
        assert_eq!(info.active, "30");
    }

    #[test]
    fn maps_native_dates_without_confusing_numbers_or_formulas() {
        let payload = json!({"sheets":[{"properties":{"sheetId":20,"title":"A","gridProperties":{"rowCount":10,"columnCount":3}},
            "data":[{"rowData":[{"values":[
                {"userEnteredValue":{"numberValue":44558},"formattedValue":"28/12/2021","effectiveFormat":{"numberFormat":{"type":"DATE"}}},
                {"userEnteredValue":{"numberValue":44558},"formattedValue":"44558","effectiveFormat":{"numberFormat":{"type":"NUMBER"}}},
                {"userEnteredValue":{"formulaValue":"=TODAY()"},"formattedValue":"28/12/2021","effectiveFormat":{"numberFormat":{"type":"DATE"}}}
            ]}]}]}]});
        let sheet = map_grid_sheet(&payload, "20").unwrap();
        assert_eq!(sheet.cells["A1"].raw, "44558");
        assert!(sheet.cells["A1"].date_value);
        assert!(!sheet.cells["B1"].date_value);
        assert!(!sheet.cells["C1"].date_value);
    }

    #[test]
    fn marks_text_that_google_would_parse_when_written_back() {
        let payload = json!({"sheets":[{"properties":{"sheetId":20,"title":"A","gridProperties":{"rowCount":10,"columnCount":5}},
            "data":[{"rowData":[{"values":[
                {"userEnteredValue":{"stringValue":"1-2"},"formattedValue":"1-2"},
                {"userEnteredValue":{"stringValue":"1-2"},"formattedValue":"1-2","effectiveFormat":{"numberFormat":{"type":"TEXT"}}},
                {"userEnteredValue":{"stringValue":"Tờ trình"},"formattedValue":"Tờ trình"},
                {"userEnteredValue":{"numberValue":12},"formattedValue":"12"},
                {"userEnteredValue":{"formulaValue":"=A1"},"formattedValue":"1-2"}
            ]}]}]}]});
        let sheet = map_grid_sheet(&payload, "20").unwrap();
        assert!(sheet.cells["A1"].text_value);
        for key in ["B1", "C1", "D1", "E1"] {
            assert!(!sheet.cells[key].text_value, "{key}");
        }
        assert_eq!(serde_json::to_value(&sheet.cells["A1"]).unwrap()["textValue"], true);
    }

    #[test]
    fn maps_grid_sheet_values_styles_merges_and_clamps_bounds() {
        let payload = json!({
            "sheets": [{
                "properties": {
                    "sheetId": 20,
                    "title": "Hồ sơ",
                    "gridProperties": { "rowCount": 120000, "columnCount": 600 }
                },
                "merges": [{
                    "startRowIndex": 0, "endRowIndex": 2,
                    "startColumnIndex": 0, "endColumnIndex": 3
                }],
                "data": [{
                    "startRow": 0,
                    "startColumn": 0,
                    "columnMetadata": [{ "pixelSize": 120 }, { "hiddenByUser": true }],
                    "rowMetadata": [{ "pixelSize": 28 }],
                    "rowData": [{
                        "values": [
                            {
                                "userEnteredValue": { "formulaValue": "=SUM(B1:B2)" },
                                "formattedValue": "15",
                                "effectiveFormat": {
                                    "horizontalAlignment": "RIGHT",
                                    "textFormat": { "bold": true, "fontSize": 12 }
                                }
                            },
                            {
                                "userEnteredValue": { "stringValue": "Tiêu đề" },
                                "formattedValue": "Tiêu đề"
                            }
                        ]
                    }]
                }]
            }]
        });
        let sheet = map_grid_sheet(&payload, "20").unwrap();
        assert!(sheet.truncated);
        assert_eq!(sheet.grid_rows, 120000);
        assert_eq!(sheet.grid_cols, 600);
        assert_eq!(sheet.max_row, MAX_ROWS);
        assert_eq!(sheet.max_col, MAX_COLS);
        assert_eq!(sheet.widths.get(&1), Some(&120));
        assert_eq!(sheet.widths.get(&2), Some(&0));
        assert_eq!(sheet.heights.get(&1), Some(&28));
        assert_eq!(
            sheet.merges,
            vec![GSheetMerge {
                r1: 1,
                c1: 1,
                r2: 2,
                c2: 3
            }]
        );
        assert_eq!(sheet.cells["A1"].raw, "=SUM(B1:B2)");
        assert_eq!(sheet.cells["A1"].text, "15");
        assert!(sheet.cells["A1"].formula);
        assert_eq!(sheet.cells["A1"].style.bold, Some(true));
        assert_eq!(sheet.cells["A1"].style.align.as_deref(), Some("right"));
        assert_eq!(sheet.cells["B1"].raw, "Tiêu đề");
    }

    #[test]
    fn keeps_borders_on_empty_cells_and_resolves_the_sheet_theme() {
        let payload = json!({
            "properties": {
                "spreadsheetTheme": {
                    "primaryFontFamily": "Times New Roman",
                    "themeColors": [{"colorType":"ACCENT1","color":{"rgbColor":{"blue":1.0}}}]
                },
                "defaultFormat": {"textFormat":{"foregroundColorStyle":{"themeColor":"ACCENT1"}}}
            },
            "sheets": [{
                "properties": {"sheetId":20,"title":"43-209","gridProperties":{"rowCount":60,"columnCount":8,"hideGridlines":true}},
                "data":[{
                    "startRow":3,"startColumn":3,"rowMetadata":[{"pixelSize":21},{"pixelSize":77}],"columnMetadata":[{"pixelSize":310}],
                    "rowData":[{"values":[{"effectiveFormat":{
                        "wrapStrategy":"WRAP","textFormat":{"fontSize":15},
                        "backgroundColorStyle":{"themeColor":"ACCENT1"},"backgroundColor":{"red":1},
                        "borders":{
                            "top":{"style":"SOLID","colorStyle":{"rgbColor":{}}},
                            "bottom":{"style":"DOUBLE","colorStyle":{"themeColor":"ACCENT1"},"color":{"red":1}},
                            "left":{"style":"SOLID_MEDIUM"},
                            "right":{"style":"NONE"}
                        }
                    }},{"effectiveFormat":{"borders":{"right":{"style":"DASHED"}}}}]}]
                }]
            }]
        });
        let sheet = map_grid_sheet(&payload, "20").unwrap();
        assert!(sheet.hide_gridlines);
        assert_eq!((sheet.heights[&4], sheet.heights[&5], sheet.widths[&4]), (21, 77, 310));
        assert_eq!(sheet.default_style.font.as_deref(), Some("Times New Roman"));
        assert_eq!(sheet.default_style.color.as_deref(), Some("#0000FF"));
        let cell = &sheet.cells["D4"];
        assert_eq!(cell.style.fill.as_deref(), Some("#0000FF"));
        assert_eq!(cell.style.wrap_mode.as_deref(), Some("wrap"));
        assert_eq!(sheet.cells["E4"].style.borders["right"].style, "DASHED");
        assert_eq!(serde_json::to_value(&cell.style.borders).unwrap(), json!({
            "top": {"style":"SOLID","color":"#000000"},
            "bottom": {"style":"DOUBLE","color":"#0000FF"},
            "left": {"style":"SOLID_MEDIUM","color":"#000000"}
        }));
    }

    #[test]
    fn preserves_entered_format_and_rejects_other_sheet_ids() {
        let payload = json!({"properties":{"defaultFormat":{"wrapStrategy":"OVERFLOW_CELL","textFormat":{"foregroundColorStyle":{"rgbColor":{}}}}},"sheets":[{"properties":{"title":"A"},
            "data":[{"rowData":[{"values":[{"effectiveFormat":{"wrapStrategy":"LEGACY_WRAP","textFormat":{"bold":true}},
                "userEnteredFormat":{"wrapStrategy":"LEGACY_WRAP", "verticalAlignment":"MIDDLE",
                    "textFormat":{"bold":false,"foregroundColor":{},"foregroundColorStyle":{"themeColor":"TEXT"}}}},
                {"effectiveFormat":{"wrapStrategy":"CLIP"}}, {"effectiveFormat":{"wrapStrategy":"OVERFLOW_CELL"}}]}]}]}]});
        let sheet = map_grid_sheet(&payload, "0").unwrap();
        let mut metadata = payload.clone();
        metadata["spreadsheetId"] = json!("sheet-with-default-id");
        assert_eq!(map_spreadsheet_info(&metadata, Some(0)).unwrap().active, "0");
        assert_eq!(sheet.default_style.wrap_mode.as_deref(), Some("overflow"));
        assert_eq!(sheet.default_style.color.as_deref(), Some("#000000"));
        let cell = &sheet.cells["A1"];
        assert_eq!(cell.style.wrap_mode.as_deref(), Some("wrap"));
        assert_eq!(cell.style.wrap, Some(true));
        assert_eq!(cell.entered_format["bold"], false);
        assert_eq!(cell.entered_format["wrapMode"], "legacyWrap");
        assert_eq!(cell.entered_format["valign"], "center");
        assert_eq!(cell.entered_format["color"], json!({"colorStyle":{"themeColor":"TEXT"},"legacyColor":{}}));
        assert_eq!(sheet.cells["B1"].style.wrap_mode.as_deref(), Some("clip"));
        assert_eq!(sheet.cells["C1"].style.wrap_mode.as_deref(), Some("overflow"));
        assert!(map_grid_sheet(&payload, "12").is_err());
    }

    #[test]
    fn maps_poll_values_and_omits_empty_cells() {
        let formulas = vec![vec![json!("=1+2"), json!(""), json!("abc"), json!("=IF(1=1,\"\",\"x\")")]];
        let formatted = vec![vec![json!("3"), json!(""), json!("abc"), json!("")]];
        let map = map_poll_values(&formulas, &formatted);
        assert_eq!(map.len(), 3);
        assert_eq!(
            map.get("A1"),
            Some(&PollCell {
                raw: "=1+2".into(),
                text: "3".into(),
                formula: true
            })
        );
        assert!(!map.contains_key("B1"));
        assert_eq!(
            map.get("C1"),
            Some(&PollCell {
                raw: "abc".into(),
                text: "abc".into(),
                formula: false
            })
        );
        assert_eq!(
            map.get("D1"),
            Some(&PollCell {
                raw: "=IF(1=1,\"\",\"x\")".into(),
                text: "".into(),
                formula: true
            })
        );
    }

    #[test]
    fn map_grid_sheet_reads_black_tab_color_when_ranges_filters_to_single_sheet() {
        let payload = json!({
            "sheets": [
                {
                    "properties": { "sheetId": 10, "title": "Ho so 01", "tabColorStyle": { "rgbColor": {} } },
                    "data": [{ "rowData": [] }]
                }
            ]
        });
        let sheet = map_grid_sheet(&payload, "10").unwrap();
        assert_eq!(sheet.color, "#000000");
    }

    #[test]
    fn maps_cell_notes_including_on_blank_cells() {
        let payload = json!({
            "sheets": [{
                "properties": { "sheetId": 10, "title": "Sheet1" },
                "data": [{
                    "rowData": [{
                        "values": [
                            { "note": "Thieu so chung tu" },
                            { "userEnteredValue": { "stringValue": "OK" }, "formattedValue": "OK", "note": "" }
                        ]
                    }]
                }]
            }]
        });
        let sheet = map_grid_sheet(&payload, "10").unwrap();
        assert_eq!(sheet.cells["A1"].raw, "");
        assert_eq!(sheet.cells["A1"].note.as_deref(), Some("Thieu so chung tu"));
        assert_eq!(sheet.cells["B1"].note, None);
    }

    #[test]
    fn maps_threaded_comments_and_anchors_onto_target_cells() {
        let payload = json!({
            "comments": [
                {
                    "commentId": "c1",
                    "anchorId": "a1",
                    "status": "OPEN",
                    "headPost": {
                        "postId": "p1",
                        "content": "Thieu so chung tu",
                        "createTime": "2026-12-15T01:00:00Z",
                        "author": { "displayName": "Lan", "me": false }
                    },
                    "replies": [
                        {
                            "postId": "p2",
                            "content": "Da bo sung",
                            "commentAction": "RESOLVE",
                            "author": { "displayName": "Bot", "me": true }
                        }
                    ]
                },
                {
                    "commentId": "c_other",
                    "anchorId": "a_other_sheet",
                    "status": "OPEN",
                    "headPost": { "postId": "p9", "content": "Other sheet" }
                }
            ],
            "sheets": [{
                "properties": { "sheetId": 10, "title": "Sheet1" },
                "commentAnchors": [
                    { "anchorId": "a1", "range": { "sheetId": 10, "startRowIndex": 2, "endRowIndex": 3, "startColumnIndex": 1, "endColumnIndex": 2 } }
                ],
                "data": [{ "rowData": [] }]
            }]
        });
        let sheet = map_grid_sheet(&payload, "10").unwrap();
        assert_eq!(sheet.max_row, 3);
        assert_eq!(sheet.max_col, 2);
        let cell = &sheet.cells["B3"];
        assert_eq!(cell.comments.len(), 1);
        assert_eq!(cell.comments[0].comment_id, "c1");
        assert_eq!(cell.comments[0].head_post.author.as_ref().unwrap().display_name, "Lan");
        assert_eq!(cell.comments[0].replies[0].comment_action.as_deref(), Some("RESOLVE"));
    }
}

#[cfg(test)]
mod print_tab_tests {
    use super::*;
    use serde_json::json;

    #[test]
    fn print_tabs_include_hidden_sheets_in_sheet_order_with_theme_colors() {
        let body = json!({
            "properties": {"spreadsheetTheme": {"themeColors": [
                {"colorType": "ACCENT2", "color": {"rgbColor": {"red": 0.91764706, "green": 0.2, "blue": 0.13725491}}}
            ]}},
            "sheets": [
                {"properties": {"sheetId": 9, "title": "2-15", "index": 2, "hidden": true, "tabColorStyle": {"rgbColor": {"red": 1.0}}}},
                {"properties": {"title": "1-01", "index": 0, "tabColorStyle": {"themeColor": "ACCENT2"}}},
                {"properties": {"sheetId": 4, "title": "Mẫu", "index": 1}}
            ]
        });
        let tabs = map_print_tabs(&body);
        let names: Vec<_> = tabs.iter().map(|t| t.name.as_str()).collect();
        assert_eq!(names, ["1-01", "Mẫu", "2-15"]);
        assert_eq!(tabs[0].id, "0");
        assert_eq!(tabs[0].color, "#EA3323");
        assert_eq!(tabs[1].color, "");
        assert!(tabs[2].hidden);
        assert_eq!(tabs[2].color, "#FF0000");
    }

    #[test]
    fn tab_names_include_hidden_tabs_from_minimal_fields() {
        let body = json!({
            "spreadsheetId": "book-1",
            "sheets": [
                {"properties": {"title": "Sheet1"}},
                {"properties": {"sheetId": 9, "title": "2-15", "hidden": true}}
            ]
        });
        let tabs = map_tab_names(&body);
        assert_eq!(tabs, vec![
            TabNameInfo { id: "0".into(), name: "Sheet1".into(), hidden: false },
            TabNameInfo { id: "9".into(), name: "2-15".into(), hidden: true },
        ]);
    }

    #[test]
    fn clears_only_tabs_that_kept_their_name_and_export_color() {
        let body = json!({"sheets": [
            {"properties": {"sheetId": 1, "title": "1-01", "index": 0, "tabColorStyle": {"rgbColor": {"red": 1.0}}}},
            {"properties": {"sheetId": 2, "title": "1-02", "index": 1, "tabColorStyle": {"rgbColor": {"green": 1.0}}}},
            {"properties": {"sheetId": 3, "title": "1-03 moi", "index": 2, "tabColorStyle": {"rgbColor": {"red": 1.0}}}},
            {"properties": {"sheetId": 4, "title": "1-04", "index": 3, "hidden": true, "tabColorStyle": {"rgbColor": {"red": 1.0}}}}
        ]});
        let item = |id: &str, name: &str| TabColorExpectation { id: id.into(), name: name.into(), color: "#ff0000".into() };
        let items = [item("1", "1-01"), item("1", "1-01"), item("2", "1-02"), item("3", "1-03"), item("4", "1-04")];
        let (requests, result) = plan_clear_tab_colors(&body, &items);
        assert_eq!(result.cleared, ["1-01", "1-04"]);
        assert_eq!(result.kept, ["1-02"]);
        assert_eq!(result.skipped, ["1-03"]);
        assert_eq!(requests.len(), 2);
        assert_eq!(requests[1], json!({"updateSheetProperties": {"properties": {"sheetId": 4}, "fields": "tabColorStyle,tabColor"}}));
    }

    #[test]
    fn batches_tab_color_changes_with_expected_color_guards_and_uncolored_tabs() {
        let body = json!({"sheets": [
            {"properties": {"sheetId": 1, "title": "1-01", "index": 0, "tabColorStyle": {"rgbColor": {"red": 1.0}}}},
            {"properties": {"sheetId": 2, "title": "1-02", "index": 1}},
            {"properties": {"sheetId": 3, "title": "1-03", "index": 2, "tabColorStyle": {"rgbColor": {"green": 1.0}}}},
            {"properties": {"sheetId": 4, "title": "1-04 moi", "index": 3, "tabColorStyle": {"rgbColor": {"red": 1.0}}}},
            {"properties": {"sheetId": 5, "title": "1-05", "index": 4, "hidden": true, "tabColorStyle": {"rgbColor": {"red": 1.0}}}}
        ]});
        let item = |id: &str, name: &str, color: &str| TabColorExpectation {
            id: id.into(),
            name: name.into(),
            color: color.into(),
        };
        let items = [
            item("1", "1-01", "#ff0000"),
            item("1", "1-01", "#ff0000"),
            item("2", "1-02", ""),
            item("3", "1-03", "#00ff00"),
            item("3", "1-03", "#ff0000"),
            item("4", "1-04", "#ff0000"),
            item("5", "1-05", "#FF0000"),
        ];
        let (requests, result) = plan_batch_tab_colors(&body, &items, "#00FF00").unwrap();
        assert_eq!(result.updated, ["1-01", "1-02", "1-05"]);
        assert_eq!(result.unchanged, ["1-03"]);
        assert!(result.kept.is_empty());
        assert_eq!(result.skipped, ["1-04"]);
        assert_eq!(requests.len(), 3);
        assert_eq!(
            requests[0].pointer("/updateSheetProperties/properties/tabColorStyle/rgbColor/green"),
            Some(&json!(1.0))
        );
        assert_eq!(
            requests[2].pointer("/updateSheetProperties/properties/sheetId"),
            Some(&json!(5))
        );

        let mismatch = [item("3", "1-03", "#ff0000")];
        let (req_m, res_m) = plan_batch_tab_colors(&body, &mismatch, "#000000").unwrap();
        assert!(req_m.is_empty());
        assert_eq!(res_m.kept, ["1-03"]);

        let clear_items = [item("1", "1-01", "#ff0000"), item("2", "1-02", "")];
        let (req_c, res_c) = plan_batch_tab_colors(&body, &clear_items, "").unwrap();
        assert_eq!(res_c.updated, ["1-01"]);
        assert_eq!(res_c.unchanged, ["1-02"]);
        assert_eq!(req_c, [json!({"updateSheetProperties": {"properties": {"sheetId": 1}, "fields": "tabColorStyle,tabColor"}})]);

        assert!(plan_batch_tab_colors(&body, &items, "red").is_err());
        assert!(plan_batch_tab_colors(&body, &items, "#12345").is_err());
    }
}
