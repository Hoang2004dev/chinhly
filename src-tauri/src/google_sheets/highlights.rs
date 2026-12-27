//! Display-only snapshot and background-only updates for dossier checks.
use super::{
    catalog::{
        array, locked_intervals, sheet_number, CatalogGrid, CatalogTab, FIRST_ROW, MAX_CHANGES,
        MAX_TABS,
    },
    GoogleSheetsApi,
};
use crate::gsheet_model::{a1_cell, GSheetMerge, MAX_ROWS};
use serde::{Deserialize, Serialize};
use serde_json::{json, Value};
use sha2::Digest;
use std::collections::{HashMap, HashSet};

const COLUMNS: [u32; 5] = [1, 2, 3, 6, 8];
const READ_FIELDS: &str = "spreadsheetId,sheets(properties(sheetId,title,hidden,sheetType,gridProperties(rowCount,columnCount)),merges,\
    protectedRanges(range,warningOnly,unprotectedRanges),\
    data(startRow,startColumn,rowData(values(userEnteredValue,formattedValue,effectiveValue,userEnteredFormat(backgroundColor,backgroundColorStyle,numberFormat(type,pattern))))))";

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub struct HighlightSheet {
    id: String,
    name: String,
    cells: HashMap<String, HighlightCell>,
    merges: Vec<GSheetMerge>,
    protected: bool,
    truncated: bool,
    signature: String,
    max_col: u32,
}

#[derive(Serialize, Default)]
#[serde(rename_all = "camelCase")]
struct HighlightCell {
    text: String,
    fill: String,
    #[serde(skip_serializing_if = "std::ops::Not::not")]
    locked: bool,
    #[serde(skip_serializing_if = "std::ops::Not::not")]
    wrong_date_format: bool,
    #[serde(skip_serializing_if = "std::ops::Not::not")]
    formula: bool,
}

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
pub struct HighlightBatch {
    id: String,
    changes: Vec<HighlightChange>,
    #[serde(default)]
    clear: bool,
    #[serde(default)]
    whole_sheet: bool,
}

#[derive(Deserialize, Clone)]
#[serde(deny_unknown_fields)]
struct HighlightChange {
    r: u32,
    c: u32,
}

// A theme can resolve to the same visible RGB as our red. Keep it distinct,
// even if Google also returns a legacy backgroundColor fallback.
fn fill_color(fmt: &Value) -> String {
    let rgb = if let Some(style) = fmt.get("backgroundColorStyle") {
        &style["rgbColor"]
    } else if let Some(color) = fmt.get("backgroundColor") {
        color
    } else {
        return String::new();
    };
    if !rgb.is_object() || rgb["alpha"].as_f64().is_some_and(|a| a != 1.0) {
        return "theme".into();
    }
    // An empty RGB object is black, as Google omits zero-valued channels.
    let byte =
        |k: &str| (rgb[k].as_f64().unwrap_or_default().clamp(0.0, 1.0) * 255.0).round() as u8;
    format!(
        "#{:02X}{:02X}{:02X}",
        byte("red"),
        byte("green"),
        byte("blue")
    )
}

fn mark_protected(
    cells: &mut HashMap<String, HighlightCell>,
    protections: &[Value],
    max_col: u32,
    last: u32,
) -> bool {
    if last < FIRST_ROW || max_col == 0 || protections.is_empty() {
        return false;
    }
    let mut locked = vec![0u8; last as usize + 1];
    let mut target = 0u8;
    for c in COLUMNS.into_iter().filter(|c| *c <= max_col) {
        let bit = 1u8 << (c - 1);
        target |= bit;
        for p in protections {
            for (from, to) in locked_intervals(p, c, last) {
                for mask in &mut locked[from as usize..=to as usize] {
                    *mask |= bit;
                }
            }
        }
    }
    if locked[FIRST_ROW as usize..]
        .iter()
        .all(|mask| *mask == target)
    {
        return true;
    }
    for (r, mask) in locked.into_iter().enumerate().filter(|(_, m)| *m != 0) {
        for c in COLUMNS {
            if mask & (1 << (c - 1)) != 0 {
                cells.entry(a1_cell(r as u32, c)).or_default().locked = true;
            }
        }
    }
    false
}

// A native date like 01/02/2024 can look valid with the month displayed
// first. Only override the display check when the date order is explicit.
fn wrong_date_format(format: &Value) -> bool {
    if !matches!(format["type"].as_str(), Some("DATE" | "DATE_TIME")) {
        return false;
    }
    let Some(pattern) = format["pattern"].as_str() else {
        return false;
    };
    let mut normalized = String::new();
    let mut chars = pattern.chars();
    while let Some(ch) = chars.next() {
        match ch {
            ';' => break, // Positive date serials use the first section.
            '[' => {
                chars.find(|ch| *ch == ']');
            }
            '\\' | '"' => continue, // Escaped and quoted slashes.
            _ => normalized.push(ch.to_ascii_lowercase()),
        }
    }
    let fields: Vec<char> = normalized.chars().filter(|ch| matches!(ch, 'd' | 'm' | 'y'))
        .fold(Vec::new(), |mut fields, ch| { if fields.last() != Some(&ch) { fields.push(ch); } fields });
    fields.len() >= 3 && fields[..3] != ['d', 'm', 'y']
}

fn compact_sheet(tab: &CatalogTab, grid: CatalogGrid) -> Result<HighlightSheet, String> {
    let mut digest = grid.digest;
    let mut cells = HashMap::new();
    let mut last = 0;
    for (row, col, address) in [(0, 0, "A3"), (1, 7, "H4")] {
        if let Some(cell) = grid.headers.get(row).and_then(|r| array(r, "values").get(col)) {
            let text = cell["formattedValue"].as_str().unwrap_or_default();
            if !text.is_empty() {
                serde_json::to_writer(&mut digest, &(address, text)).map_err(|e| e.to_string())?;
                cells.insert(address.to_string(), HighlightCell {
                    text: text.into(),
                    ..Default::default()
                });
            }
        }
    }
    for (offset, row) in grid.data.iter().enumerate() {
        let r = FIRST_ROW + offset as u32;
        for (col, cell) in array(row, "values").iter().take(8).enumerate() {
            let c = col as u32 + 1;
            let text = cell["formattedValue"].as_str().unwrap_or_default();
            let input = &cell["userEnteredValue"];
            let effective = &cell["effectiveValue"];
            let date_format = if c == 3 {
                cell["userEnteredFormat"].get("numberFormat")
            } else {
                None
            };
            // Adding a fill can extend rowData or the values array. Neither
            // color-only cells nor the resulting padding change the data hash.
            if !input.is_null() || !effective.is_null() || !text.is_empty() || date_format.is_some()
            {
                serde_json::to_writer(&mut digest, &(r, c, input, effective, text, date_format))
                    .map_err(|e| e.to_string())?;
            }
            let present = !text.trim().is_empty();
            if present {
                last = r;
            }
            // Preserve the exact displayed values for the checked columns.
            // Quick scans only need presence for D:E and G.
            let (display, fill) = if tab.detailed || COLUMNS.contains(&c) {
                (text, fill_color(&cell["userEnteredFormat"]))
            } else if present {
                ("1", String::new())
            } else {
                continue;
            };
            let formula = tab.detailed && input["formulaValue"].is_string();
            if !display.is_empty() || !fill.is_empty() || formula {
                cells.insert(
                    a1_cell(r, c),
                    HighlightCell {
                        text: display.into(),
                        fill,
                        locked: false,
                        formula,
                        wrong_date_format: effective["numberValue"].is_number()
                            && date_format.is_some_and(wrong_date_format),
                    },
                );
            }
        }
    }
    let protected = mark_protected(&mut cells, grid.protected_ranges, grid.max_col, last);
    Ok(HighlightSheet {
        id: tab.id.clone(),
        name: tab.name.clone(),
        cells,
        merges: grid.merges,
        protected,
        truncated: grid.truncated,
        signature: format!("{:x}", digest.finalize()),
        max_col: grid.max_col,
    })
}

fn write_requests(batches: &mut [HighlightBatch]) -> Result<Vec<Value>, String> {
    if !(1..=MAX_TABS).contains(&batches.len())
        || batches.iter().map(|b| b.changes.len()).sum::<usize>() > MAX_CHANGES
    {
        return Err("Mỗi lượt tô nền cần từ 1 đến 20 tab, tối đa 50.000 ô.".into());
    }
    let mut seen = HashSet::new();
    let mut requests = Vec::new();
    for batch in batches {
        let id = sheet_number(&batch.id)?;
        if !seen.insert(id) || (!batch.whole_sheet && batch.changes.is_empty()) {
            return Err("Tab bị trùng hoặc không có ô cần tô.".into());
        }
        if batch.whole_sheet {
            if !batch.clear || !batch.changes.is_empty() {
                return Err("Yêu cầu bỏ nền toàn tab không hợp lệ.".into());
            }
            requests.push(json!({"repeatCell":{
                "range":{"sheetId":id},
                "cell":{"userEnteredFormat":{}},
                "fields":"userEnteredFormat.backgroundColorStyle,userEnteredFormat.backgroundColor"
            }}));
            continue;
        }
        batch.changes.sort_unstable_by_key(|ch| (ch.c, ch.r));
        let mut regions: Vec<GSheetMerge> = Vec::new();
        for ch in &batch.changes {
            if !(FIRST_ROW..=MAX_ROWS).contains(&ch.r) || !COLUMNS.contains(&ch.c) {
                return Err("Chỉ được tô nền cột A, B, C, F và H từ dòng 5 đến 100.000.".into());
            }
            if let Some(run) = regions.last_mut().filter(|run| run.c1 == ch.c) {
                if run.r2 == ch.r {
                    return Err("Danh sách ô cần tô bị trùng.".into());
                }
                if run.r2 + 1 == ch.r {
                    run.r2 = ch.r;
                    continue;
                }
            }
            regions.push(GSheetMerge {
                r1: ch.r,
                r2: ch.r,
                c1: ch.c,
                c2: ch.c,
            });
        }
        // Combine adjacent columns only if both runs cover exactly the same rows.
        regions.sort_unstable_by_key(|a| (a.r1, a.r2, a.c1));
        let mut runs = regions.into_iter().peekable();
        while let Some(mut run) = runs.next() {
            while let Some(next) =
                runs.next_if(|n| n.r1 == run.r1 && n.r2 == run.r2 && n.c1 == run.c2 + 1)
            {
                run.c2 = next.c2;
            }
            let (cell, fields) = if batch.clear {
                (json!({"userEnteredFormat":{}}), "userEnteredFormat.backgroundColorStyle,userEnteredFormat.backgroundColor")
            } else {
                (json!({"userEnteredFormat":{"backgroundColorStyle":{"rgbColor":{
                    "red":234.0/255.0,"green":51.0/255.0,"blue":35.0/255.0
                }}}}), "userEnteredFormat.backgroundColorStyle")
            };
            requests.push(json!({"repeatCell":{
                "range":{"sheetId":id,"startRowIndex":run.r1-1,"endRowIndex":run.r2,
                    "startColumnIndex":run.c1-1,"endColumnIndex":run.c2},
                "cell":cell,
                "fields":fields
            }}));
        }
    }
    Ok(requests)
}

impl GoogleSheetsApi {
    pub async fn read_highlights(
        &self,
        book: &str,
        tabs: &[CatalogTab],
    ) -> Result<Vec<HighlightSheet>, String> {
        self.read_catalog(book, tabs, READ_FIELDS, compact_sheet)
            .await
    }
    pub async fn write_highlights(
        &self,
        book: &str,
        mut batches: Vec<HighlightBatch>,
    ) -> Result<(), String> {
        let requests = write_requests(&mut batches)?;
        self.write_catalog(book, requests).await
    }
}

#[cfg(test)]
mod tests {
    use super::super::catalog::{map_sheets, read_filters};
    use super::*;

    fn tabs() -> Vec<CatalogTab> {
        vec![CatalogTab {
            id: "8".into(),
            name: "1-3".into(),
            detailed: false,
        }]
    }
    fn example() -> Value {
        json!({"spreadsheetId":"book","sheets":[{
            "properties":{"sheetId":8,"title":"1-3","gridProperties":{"rowCount":30,"columnCount":12}},
            "protectedRanges":[{"range":{"endRowIndex":4}}],
            "merges":[{"startRowIndex":4,"endRowIndex":6,"startColumnIndex":3,"endColumnIndex":5}],
            "data":[{"startRow":4,"rowData":[
                {"values":[
                    {"formattedValue":" 004 "},
                    {"formattedValue":" 03/UBND ","userEnteredFormat":{"backgroundColorStyle":{"themeColor":"ACCENT1"},"backgroundColor":{"red":1}}},
                    {"formattedValue":"01/02/1974","userEnteredValue":{"formulaValue":"=A2"}},
                    {"userEnteredFormat":{"backgroundColor":{"green":1}}},
                    {"formattedValue":"private"},
                    {"formattedValue":" 2–5 ","userEnteredFormat":{"backgroundColorStyle":{"rgbColor":{"blue":1}}}},
                    {"formattedValue":"notes"},
                    {"formattedValue":"0"}
                ]},
                {"values":[{"formattedValue":"heading"},{},{"formattedValue":" 1973 "}]},
                {"values":[{},{"userEnteredFormat":{"backgroundColor":{"green":1}}},{},{},{},{},{},{"formattedValue":"record"}]}
            ]}]
        }]})
    }
    fn read(mut data: Value) -> Result<HighlightSheet, String> {
        Ok(map_sheets("book", &tabs(), &mut data, compact_sheet)?.remove(0))
    }
    #[test]
    fn filtered_reads_preserve_a_b_c_f_and_only_send_presence_for_other_columns() {
        assert_eq!(
            read_filters(&tabs()).unwrap()["dataFilters"][0]["gridRange"],
            json!({"sheetId":8,"startRowIndex":4,"endRowIndex":100000,"startColumnIndex":0,"endColumnIndex":8})
        );
        assert!(READ_FIELDS.contains(
            "userEnteredFormat(backgroundColor,backgroundColorStyle,numberFormat(type,pattern))"
        ));
        assert!(READ_FIELDS.contains("warningOnly"));
        assert!(!READ_FIELDS.contains("effectiveFormat"));
        assert_eq!(
            READ_FIELDS.matches('(').count(),
            READ_FIELDS.matches(')').count()
        );
        let data = serde_json::to_value(read(example()).unwrap()).unwrap();
        assert_eq!(data["maxCol"], 12);
        assert_eq!(data["protected"], false);
        assert_eq!(data["merges"][0], json!({"r1":5,"r2":6,"c1":4,"c2":5}));
        let cells = &data["cells"];
        for key in ["E5", "G5"] {
            assert_eq!(cells[key], json!({"text":"1","fill":""}));
        }
        assert_eq!(cells["H5"], json!({"text":"0","fill":""}));
        assert_eq!(cells["H7"], json!({"text":"record","fill":""}));
        assert_eq!(cells["A5"]["text"], " 004 ");
        assert_eq!(cells["A6"]["text"], "heading");
        assert_eq!(cells["B5"]["text"], " 03/UBND ");
        assert_eq!(cells["C5"], json!({"text":"01/02/1974","fill":""}));
        assert_eq!(cells["C6"]["text"], " 1973 ");
        assert_eq!(cells["F5"], json!({"text":" 2–5 ","fill":"#0000FF"}));
        assert_eq!(cells["B5"]["fill"], "theme");
        assert_eq!(cells["B7"], json!({"text":"","fill":"#00FF00"}));
        assert!(cells["D5"].is_null());
        assert_eq!(
            fill_color(&json!({"backgroundColorStyle":{"rgbColor":{}}})),
            "#000000"
        );
        assert!(!data.to_string().contains("private"));
        let mut hidden = example();
        hidden["sheets"][0]["properties"]["hidden"] = json!(true);
        assert!(read(hidden).is_err());
    }
    #[test]
    fn detailed_reads_keep_headers_and_formulas_without_shifting_records() {
        let mut selected = tabs();
        selected[0].detailed = true;
        assert_eq!(read_filters(&selected).unwrap()["dataFilters"][0]["gridRange"]["startRowIndex"], 2);
        let mut data = example();
        let grid = &mut data["sheets"][0]["data"][0];
        grid["startRow"] = json!(2);
        let rows = grid["rowData"].as_array_mut().unwrap();
        rows.insert(0, json!({"values":[{},{},{},{},{},{},{},{"formattedValue":"MSHSKT"}]}));
        rows.insert(0, json!({"values":[{"formattedValue":"Năm: 1974"}]}));
        rows[3]["values"][0] = json!({"userEnteredValue":{"formulaValue":"=A1"}});
        let read_full = |mut input| map_sheets("book", &selected, &mut input, compact_sheet).unwrap().remove(0);
        let full = read_full(data.clone());
        assert_eq!(full.cells["A3"].text, "Năm: 1974");
        assert_eq!(full.cells["H4"].text, "MSHSKT");
        assert!(full.cells["C5"].formula);
        assert!(full.cells["A6"].formula);
        assert_eq!(full.cells["E5"].text, "private");
        assert_eq!(full.cells["G5"].text, "notes");
        assert_eq!(full.cells["H7"].text, "record");
        for (r, c) in [(0, 0), (1, 7)] {
            let mut changed = data.clone();
            changed["sheets"][0]["data"][0]["rowData"][r]["values"][c]["formattedValue"] = json!("changed");
            assert_ne!(full.signature, read_full(changed).signature);
        }
    }

    #[test]
    fn clear_whole_sheet_only_resets_background() {
        let mut batches: Vec<HighlightBatch> = serde_json::from_value(json!([
            {"id":"10","clear":true,"whole_sheet":true,"changes":[]}
        ])).unwrap();
        let requests = write_requests(&mut batches).unwrap();
        assert_eq!(requests[0]["repeatCell"]["range"], json!({"sheetId":10}));
        assert_eq!(requests[0]["repeatCell"]["fields"], "userEnteredFormat.backgroundColorStyle,userEnteredFormat.backgroundColor");
        assert_eq!(requests[0]["repeatCell"]["cell"], json!({"userEnteredFormat":{}}));
    }

    #[test]
    fn clear_red_resets_only_background_fields() {
        let mut batches: Vec<HighlightBatch> = serde_json::from_value(json!([
            {"id":"10","clear":true,"changes":[{"r":5,"c":3}]}
        ])).unwrap();
        let requests = write_requests(&mut batches).unwrap();
        let change = &requests[0]["repeatCell"];
        assert_eq!(change["range"]["sheetId"], 10);
        assert_eq!(change["fields"], "userEnteredFormat.backgroundColorStyle,userEnteredFormat.backgroundColor");
        assert_eq!(change["cell"], json!({"userEnteredFormat":{}}));
    }

    #[test]
    fn numeric_dates_check_explicit_column_c_patterns_only() {
        let mut data = example();
        let value = &mut data["sheets"][0]["data"][0]["rowData"][0]["values"][2];
        value["formattedValue"] = json!("01/02/2024");
        value["effectiveValue"] = json!({"numberValue":45293});
        let snapshot = |format: Value| {
            let mut input = data.clone();
            input["sheets"][0]["data"][0]["rowData"][0]["values"][2]["userEnteredFormat"] =
                json!({"numberFormat":format});
            serde_json::to_value(read(input).unwrap()).unwrap()["cells"]["C5"].clone()
        };
        for pattern in [
            "mm/dd/yyyy",
            "yyyy-mm-dd",
        ] {
            assert_eq!(
                snapshot(json!({"type":"DATE","pattern":pattern})),
                json!({"text":"01/02/2024","fill":"","wrongDateFormat":true})
            );
        }
        for format in [
            json!({"type":"DATE"}),
            json!({"type":"DATE","pattern":""}),
            json!({"type":"NUMBER","pattern":"mm/dd/yyyy"}),
            json!({"type":"DATE","pattern":"dd/mm/yyyy"}),
            json!({"type":"DATE","pattern":"d/m/yyyy"}),
            json!({"type":"DATE","pattern":"dd/mm/yy"}),
            json!({"type":"DATE","pattern":"dd\\/mm\\/yyyy;@"}),
            json!({"type":"DATE","pattern":"DD\"/\"MM\"/\"YYYY"}),
            json!({"type":"DATE","pattern":"[$-vi-VN]dd/mm/yyyy"}),
        ] {
            assert_eq!(snapshot(format), json!({"text":"01/02/2024","fill":""}));
        }
        let mut date = data.clone();
        let value = &mut date["sheets"][0]["data"][0]["rowData"][0]["values"][2];
        value["userEnteredFormat"] =
            json!({"numberFormat":{"type":"DATE_TIME","pattern":"mm/dd/yyyy"}});
        let tab = read(date.clone()).unwrap();
        assert!(tab.cells["C5"].wrong_date_format);
        assert_ne!(tab.signature, read(data).unwrap().signature);
        date["sheets"][0]["data"][0]["rowData"][0]["values"][2]["userEnteredFormat"]
            ["backgroundColorStyle"] = json!({"rgbColor":{"red":1}});
        assert_eq!(read(date.clone()).unwrap().signature, tab.signature);
        date["sheets"][0]["data"][0]["rowData"][0]["values"][2]["effectiveValue"] =
            json!({"stringValue":"01/02/2024"});
        assert!(!read(date).unwrap().cells["C5"].wrong_date_format);
    }
    #[test]
    fn adding_fills_and_padding_preserves_signature_but_values_and_geometry_do_not() {
        let known = read(example()).unwrap().signature;
        let mut data = example();
        let rows = &mut data["sheets"][0]["data"][0]["rowData"];
        rows[0]["values"][2]["userEnteredFormat"] = json!({"backgroundColor":{"blue":1}});
        rows[1]["values"].as_array_mut().unwrap().extend([
            json!({}),
            json!({"userEnteredFormat":{"backgroundColorStyle":{"rgbColor":{}}}}),
        ]);
        rows.as_array_mut()
            .unwrap()
            .push(json!({"values":[{},{"userEnteredFormat":{"backgroundColor":{"red":1}}}]}));
        assert_eq!(read(data).unwrap().signature, known);
        for path in [
            "/properties/gridProperties/columnCount",
            "/merges/0/endRowIndex",
            "/protectedRanges/0/range/endRowIndex",
            "/data/0/rowData/0/values/0/formattedValue",
            "/data/0/rowData/0/values/1/formattedValue",
            "/data/0/rowData/0/values/2/userEnteredValue/formulaValue",
            "/data/0/rowData/0/values/5/formattedValue",
            "/data/0/rowData/0/values/7/formattedValue",
        ] {
            let mut data = example();
            *data["sheets"][0].pointer_mut(path).unwrap() = json!(22);
            assert_ne!(read(data).unwrap().signature, known);
        }
    }
    #[test]
    fn partial_locks_include_blanks_and_respect_exceptions() {
        let mut data = example();
        data["sheets"][0]["protectedRanges"] = json!([{"warningOnly":true,"range":{},"unprotectedRanges":[
            {"startRowIndex":5,"startColumnIndex":1,"endColumnIndex":3}
        ]}]);
        let tab = read(data.clone()).unwrap();
        assert!(!tab.protected);
        assert!(tab.cells["B5"].locked);
        assert!(tab.cells["A6"].locked);
        assert!(tab.cells["A7"].locked);
        assert!(!tab.cells["C6"].locked);
        assert!(tab.cells["F5"].locked);
        assert!(tab.cells["F7"].locked);
        assert!(!tab.cells["G5"].locked);
        assert!(tab.cells["H7"].locked);
        assert!(!tab.cells.contains_key("B6"));
        data["sheets"][0]["protectedRanges"] = json!([
            {"range":{"startColumnIndex":3,"endColumnIndex":5}},
            {"range":{"startColumnIndex":6,"endColumnIndex":7}}
        ]);
        let outside = read(data.clone()).unwrap();
        assert!(!outside.protected);
        assert!(outside.cells.values().all(|cell| !cell.locked));
        data["sheets"][0]["protectedRanges"] = json!([{"range":{"endColumnIndex":3}}]);
        assert!(!read(data.clone()).unwrap().protected);
        data["sheets"][0]["protectedRanges"] = json!([{"warningOnly":true,"range":{}}]);
        assert!(read(data).unwrap().protected);
    }

    fn requests(changes: Value) -> Result<Vec<Value>, String> {
        let mut batches: Vec<HighlightBatch> =
            serde_json::from_value(json!([{"id":"8","changes":changes}]))
                .map_err(|e| e.to_string())?;
        write_requests(&mut batches)
    }
    #[test]
    fn repeat_cell_only_sets_red_fill_and_never_bridges_holes() {
        let ops = requests(json!([
            {"r":6,"c":3},{"r":5,"c":2},{"r":5,"c":3},{"r":6,"c":2},
            {"r":8,"c":1},{"r":8,"c":3},{"r":100000,"c":1},{"r":5,"c":6}
        ]))
        .unwrap();
        assert_eq!(ops.len(), 5);
        let mut actual = Vec::new();
        for op in ops {
            let rep = &op["repeatCell"];
            assert_eq!(rep["fields"], "userEnteredFormat.backgroundColorStyle");
            assert_eq!(fill_color(&rep["cell"]["userEnteredFormat"]), "#EA3323");
            assert!(!op.to_string().contains("userEnteredValue"));
            let range = &rep["range"];
            assert_eq!(range["sheetId"], 8);
            for r in
                range["startRowIndex"].as_u64().unwrap()..range["endRowIndex"].as_u64().unwrap()
            {
                for c in range["startColumnIndex"].as_u64().unwrap()
                    ..range["endColumnIndex"].as_u64().unwrap()
                {
                    actual.push((r + 1, c + 1));
                }
            }
        }
        assert_eq!(
            actual,
            [
                (5, 6),
                (5, 2),
                (5, 3),
                (6, 2),
                (6, 3),
                (8, 1),
                (8, 3),
                (100000, 1)
            ]
        );
    }
    #[test]
    fn reject_wrong_columns_duplicate_targets_extra_fields_and_oversized_batches() {
        assert!(requests(json!([{"r":5,"c":8}])).is_ok());
        for c in [0, 4, 5, 7, 9, u32::MAX] {
            assert!(requests(json!([{"r":5,"c":1},{"r":5,"c":c}])).is_err());
        }
        for bad in [
            json!([]),
            json!([{"r":4,"c":2}]),
            json!([{"r":100001,"c":2}]),
            json!([{"r":5,"c":2,"value":"oops"}]),
            json!([{"r":5,"c":2},{"r":6,"c":3},{"r":5,"c":2}]),
        ] {
            assert!(requests(bad).is_err());
        }
        let batch = |i: usize| HighlightBatch {
            id: i.to_string(),
            changes: vec![HighlightChange { r: 5, c: 2 }],
            clear: false,
            whole_sheet: false,
        };
        assert!(write_requests(&mut [batch(1), batch(1)]).is_err());
        assert!(write_requests(&mut (0..=MAX_TABS).map(batch).collect::<Vec<_>>()).is_err());
        let mut large = batch(1);
        large.changes = (5..5 + MAX_CHANGES as u32 + 1)
            .map(|r| HighlightChange { r, c: 2 })
            .collect();
        assert!(write_requests(&mut [large]).is_err());
    }
}
