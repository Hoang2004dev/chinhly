//! Narrow Google Sheets reads and writes for the catalog serial-number tool.
use super::{
    catalog::{
        array, locked_intervals, sheet_number, CatalogGrid, CatalogTab, FIRST_ROW, MAX_CHANGES,
        MAX_TABS,
    },
    GoogleSheetsApi,
};
use crate::gsheet_model::{extended_value_to_raw, GSheetMerge, MAX_ROWS};
use serde::{Deserialize, Serialize};
use serde_json::{json, Value};
use sha2::Digest;
use std::collections::{HashMap, HashSet};

const READ_FIELDS: &str = "spreadsheetId,sheets(properties(sheetId,title,hidden,sheetType,gridProperties(rowCount,columnCount)),merges,\
    protectedRanges(range,unprotectedRanges),\
    data(startRow,startColumn,rowData(values(userEnteredValue,formattedValue,effectiveValue))))";

#[derive(Serialize)]
pub struct SerialSheet {
    id: String,
    name: String,
    cells: HashMap<String, SerialCell>,
    merges: Vec<GSheetMerge>,
    protected: bool,
    truncated: bool,
    signature: String,
}

#[derive(Serialize)]
struct SerialCell {
    raw: String,
    text: String,
    numeric: bool,
    formula: bool,
}

#[derive(Deserialize)]
pub struct SerialBatch {
    id: String,
    changes: Vec<SerialChange>,
}

#[derive(Deserialize)]
struct SerialChange {
    r: u32,
    c: u32,
    value: Value,
}

fn blocks_serials(protection: &Value, last: u32) -> bool {
    !locked_intervals(protection, 1, last).is_empty()
}

fn compact_sheet(tab: &CatalogTab, grid: CatalogGrid) -> Result<SerialSheet, String> {
    let mut cells = HashMap::new();
    let mut last = 0;
    // The UI compares A separately when undoing a run. Hash the remaining
    // source data with absolute coordinates, ignoring empty padding and A-only rows.
    let mut digest = grid.digest;
    for (offset, row) in grid.data.iter().enumerate() {
        let r = FIRST_ROW + offset as u32;
        let mut has_record = false;
        for (col, cell) in array(row, "values").iter().take(8).enumerate() {
            let text = cell["formattedValue"].as_str().unwrap_or_default();
            let entered = &cell["userEnteredValue"];
            if entered.is_null() && cell["effectiveValue"].is_null() && text.is_empty() {
                continue;
            }
            if col == 0 {
                // An effective value without an input can belong to an array spill.
                cells.insert(
                    format!("A{r}"),
                    SerialCell {
                        raw: extended_value_to_raw(entered).unwrap_or_else(|| text.to_owned()),
                        text: text.to_owned(),
                        numeric: entered["numberValue"].is_number(),
                        formula: entered["formulaValue"].is_string() || entered.is_null(),
                    },
                );
            } else {
                serde_json::to_writer(&mut digest, &(r, col, cell)).map_err(|e| e.to_string())?;
                has_record |= !text.trim().is_empty();
            }
        }
        if has_record {
            last = r;
            // Send a presence marker only. Record contents stay out of IPC and backups.
            cells.insert(
                format!("B{r}"),
                SerialCell {
                    raw: "1".into(),
                    text: "1".into(),
                    numeric: false,
                    formula: false,
                },
            );
        }
    }
    Ok(SerialSheet {
        id: tab.id.clone(),
        name: tab.name.clone(),
        cells,
        merges: grid.merges,
        protected: grid
            .protected_ranges
            .iter()
            .any(|p| blocks_serials(p, last)),
        truncated: grid.truncated,
        signature: format!("{:x}", digest.finalize()),
    })
}

fn serial_value(value: &Value, restore: bool) -> Result<Value, String> {
    match value {
        Value::Number(n)
            if restore
                || n.as_u64()
                    .is_some_and(|v| (1..=u64::from(MAX_ROWS)).contains(&v)) =>
        {
            Ok(json!({"userEnteredValue":{"numberValue":n}}))
        }
        Value::String(s)
            if restore
                && s.encode_utf16().count() <= 50_000
                && s.trim().bytes().all(|c| c.is_ascii_digit()) =>
        {
            Ok(json!({"userEnteredValue":{"stringValue":s}}))
        }
        Value::Null if restore => Ok(json!({})),
        _ => Err("Giá trị STT không hợp lệ.".into()),
    }
}

fn write_requests(batches: &mut [SerialBatch], restore: bool) -> Result<Vec<Value>, String> {
    if !(1..=MAX_TABS).contains(&batches.len())
        || batches.iter().map(|b| b.changes.len()).sum::<usize>() > MAX_CHANGES
    {
        return Err("Mỗi lượt ghi STT cần từ 1 đến 20 tab, tối đa 50.000 ô.".into());
    }
    let mut requests = Vec::new();
    let mut seen = HashSet::new();
    for batch in batches {
        let id = sheet_number(&batch.id)?;
        if !seen.insert(id) || batch.changes.is_empty() {
            return Err("Tab STT bị trùng hoặc không có ô cần sửa.".into());
        }
        batch.changes.sort_unstable_by_key(|change| change.r);
        let mut next = batch.changes.iter().peekable();
        while let Some(first) = next.peek() {
            let start = first.r;
            let mut rows = Vec::new();
            let mut r = start;
            while let Some(change) = next.next_if(|c| c.r == r) {
                if change.c != 1 || !(FIRST_ROW..=MAX_ROWS).contains(&r) {
                    return Err("Chỉ được đánh STT trong vùng A5:A100000.".into());
                }
                let value = serial_value(&change.value, restore)?;
                rows.push(json!({"values":[value]}));
                if next.peek().is_some_and(|c| c.r == r) {
                    return Err(format!("Ô A{r} bị trùng trong danh sách STT."));
                }
                r += 1;
            }
            // 'start' never clears adjacent cells the way an oversized 'range' would.
            requests.push(json!({"updateCells":{
                "start":{"sheetId":id, "rowIndex":start-1, "columnIndex":0},
                "rows":rows, "fields":"userEnteredValue"
            }}));
        }
    }
    Ok(requests)
}

impl GoogleSheetsApi {
    pub async fn read_serials(
        &self,
        book: &str,
        tabs: &[CatalogTab],
    ) -> Result<Vec<SerialSheet>, String> {
        self.read_catalog(book, tabs, READ_FIELDS, compact_sheet)
            .await
    }

    pub async fn write_serials(
        &self,
        book: &str,
        mut batches: Vec<SerialBatch>,
        restore: bool,
    ) -> Result<(), String> {
        let requests = write_requests(&mut batches, restore)?;
        self.write_catalog(book, requests).await
    }
}

#[cfg(test)]
mod tests {
    use super::super::catalog::{map_sheets, read_filters, MAX_READ_TABS};
    use super::*;
    fn read_result(
        book: &str,
        tabs: &[CatalogTab],
        response: &mut Value,
    ) -> Result<Vec<SerialSheet>, String> {
        map_sheets(book, tabs, response, compact_sheet)
    }

    fn tabs() -> Vec<CatalogTab> {
        serde_json::from_value(json!([{"id":"0","name":"1-1"},{"id":"9","name":"2-7"}])).unwrap()
    }

    fn example() -> Value {
        json!({"spreadsheetId":"book","sheets":[
            {"properties":{"sheetId":9,"title":"2-7","gridProperties":{"rowCount":4,"columnCount":6}}},
            {
                "properties":{"title":"1-1","gridProperties":{"rowCount":50,"columnCount":8}},
                "merges":[{"startRowIndex":5,"endRowIndex":7,"endColumnIndex":1}],
                "protectedRanges":[{"range":{"endRowIndex":4}}],
                "data":[{"startRow":4,"rowData":[
                    {"values":[
                        {"userEnteredValue":{"numberValue":3.0},"formattedValue":"003"},
                        {},{},{},{},{},{},{"userEnteredValue":{"stringValue":"ABC"},"formattedValue":"ABC"}
                    ]},
                    {"values":[{"userEnteredValue":{"stringValue":" 007 "}},{"formattedValue":" \t "}]},
                    {"values":[{"userEnteredValue":{"formulaValue":"=ROW()"},"formattedValue":"7"},{"formattedValue":"0"}]},
                    {"values":[{"effectiveValue":{"numberValue":8},"formattedValue":"8"}]}
                ]}]
            }
        ]})
    }

    #[test]
    fn filters_select_only_numbered_tabs_and_required_fields() {
        let payload = read_filters(&tabs()).unwrap();
        assert_eq!(
            payload["dataFilters"][0],
            json!({"gridRange":{
                "sheetId":0,"startRowIndex":4,"endRowIndex":100000,"startColumnIndex":0,"endColumnIndex":8
            }})
        );
        assert_eq!(payload["dataFilters"][1]["gridRange"]["sheetId"], 9);
        assert!(
            READ_FIELDS.contains("rowData(values(userEnteredValue,formattedValue,effectiveValue))")
        );
        assert!(READ_FIELDS.contains("protectedRanges("));
        assert!(!READ_FIELDS.contains("note"));
        assert_eq!(
            READ_FIELDS.matches('(').count(),
            READ_FIELDS.matches(')').count()
        );
        let mut invalid = tabs();
        invalid[0].name = "DM".to_string();
        assert!(read_filters(&invalid).is_err());
        invalid[0].name = "1-1".into();
        invalid[0].id = "9".into();
        assert!(read_filters(&invalid).is_err());
        assert!(read_filters(&[]).is_err());
        let max_batch: Vec<CatalogTab> = (0..MAX_READ_TABS)
            .map(|i| CatalogTab {
                id: i.to_string(),
                name: format!("{}-1", i + 1),
                detailed: false,
            })
            .collect();
        assert_eq!(
            read_filters(&max_batch).unwrap()["dataFilters"]
                .as_array()
                .unwrap()
                .len(),
            MAX_READ_TABS
        );
        let mut too_many = max_batch;
        too_many.push(CatalogTab {
            id: MAX_READ_TABS.to_string(),
            name: "99-1".into(),
            detailed: false,
        });
        assert!(read_filters(&too_many).is_err());
    }

    #[test]
    fn reads_match_id_and_title_and_preserve_typed_stt_without_leaking_contents() {
        let result = read_result("book", &tabs(), &mut example()).unwrap();
        let first = &result[0];
        assert_eq!(first.id, "0");
        assert!(!first.protected);
        assert_eq!(first.cells["A5"].raw, "3");
        assert_eq!(first.cells["A5"].text, "003");
        assert!(first.cells["A5"].numeric);
        assert_eq!(first.cells["A6"].raw, " 007 ");
        assert!(!first.cells["A6"].numeric);
        assert!(first.cells["A7"].formula);
        assert!(first.cells["A8"].formula);
        assert_eq!(first.cells["B5"].text, "1");
        assert!(first.cells.contains_key("B7"));
        assert!(!first.cells.contains_key("B6"));
        assert!(!serde_json::to_string(first).unwrap().contains("ABC"));
        assert_eq!(
            first.merges,
            vec![GSheetMerge {
                r1: 6,
                r2: 7,
                c1: 1,
                c2: 1
            }]
        );
        assert!(result[1].cells.is_empty());
        assert!(read_result("different", &tabs(), &mut example()).is_err());
        for (key, invalid) in [
            ("title", json!("1-renamed")),
            ("hidden", json!(true)),
            ("sheetId", json!(42)),
        ] {
            let mut changed = example();
            changed["sheets"][1]["properties"][key] = invalid;
            assert!(read_result("book", &tabs(), &mut changed).is_err());
        }
    }

    #[test]
    fn undo_signature_ignores_stt_but_checks_record_order_source_and_geometry() {
        let signature = |mut response: Value| {
            read_result("book", &tabs(), &mut response)
                .unwrap()
                .remove(0)
                .signature
        };
        let known = signature(example());
        assert_eq!(known.len(), 64);
        let mut changed = example();
        changed["sheets"][1]["data"][0]["rowData"][0]["values"][0] =
            json!({"userEnteredValue":{"numberValue":1}});
        assert_eq!(signature(changed), known);
        for key in ["userEnteredValue", "formattedValue"] {
            let mut changed = example();
            changed["sheets"][1]["data"][0]["rowData"][0]["values"][7][key] = json!("XYZ");
            assert_ne!(signature(changed), known);
        }
        let mut changed = example();
        changed["sheets"][1]["merges"] = json!([]);
        assert_ne!(signature(changed), known);
        let mut changed = example();
        changed["sheets"][1]["properties"]["gridProperties"]["rowCount"] = json!(100001);
        assert!(read_result("book", &tabs(), &mut changed).unwrap()[0].truncated);
        assert_ne!(signature(changed), known);
        // Key order in incoming JSON must never perturb the SHA-256 signature.
        let reordered: Value = serde_json::from_str(
            r#"{"sheets":[
                {"properties":{"gridProperties":{"columnCount":6,"rowCount":4},"title":"2-7","sheetId":9}},
                {
                    "data":[{"rowData":[
                        {"values":[
                            {"formattedValue":"003","userEnteredValue":{"numberValue":3.0}},
                            {},{},{},{},{},{},{"formattedValue":"ABC","userEnteredValue":{"stringValue":"ABC"}}
                        ]},
                        {"values":[{"userEnteredValue":{"stringValue":" 007 "}},{"formattedValue":" \t "}]},
                        {"values":[{"formattedValue":"7","userEnteredValue":{"formulaValue":"=ROW()"}},{"formattedValue":"0"}]},
                        {"values":[{"formattedValue":"8","effectiveValue":{"numberValue":8}}]}
                    ],"startRow":4}],
                    "protectedRanges":[{"range":{"endRowIndex":4}}],
                    "merges":[{"endColumnIndex":1,"endRowIndex":7,"startRowIndex":5}],
                    "properties":{"gridProperties":{"columnCount":8,"rowCount":50},"title":"1-1"}
                }
            ],"spreadsheetId":"book"}"#,
        )
        .unwrap();
        assert_eq!(signature(reordered), known);
    }

    #[test]
    fn protection_on_target_rows_of_column_a_blocks_a_tab_even_for_the_owner() {
        for allowed in [
            json!({"range":{"endRowIndex":4}}),
            json!({"range":{"startColumnIndex":1}}),
            json!({"range":{"startRowIndex":7}}),
            json!({"range":{},"unprotectedRanges":[{"startRowIndex":5},{"startRowIndex":4,"endRowIndex":5}]}),
        ] {
            assert!(!blocks_serials(&allowed, 7));
        }
        assert!(blocks_serials(&json!({"range":{}}), 7));
        assert!(blocks_serials(&json!({"range":{},"warningOnly":true}), 7));
        assert!(blocks_serials(
            &json!({"range":{},"requestingUserCanEdit":true}),
            7
        ));
        assert!(blocks_serials(
            &json!({"range":{},"unprotectedRanges":[{"endRowIndex":6}]}),
            7
        ));
        assert!(blocks_serials(&json!({"range":{"startRowIndex":6}}), 7));
    }

    fn requests(changes: Value, restore: bool) -> Result<Vec<Value>, String> {
        let mut batches: Vec<SerialBatch> =
            serde_json::from_value(json!([{"id":"9","changes":changes}])).unwrap();
        write_requests(&mut batches, restore)
    }

    #[test]
    fn forward_writes_coalesce_consecutive_rows_only_and_reject_unsafe_payloads() {
        let ops = requests(
            json!([
                {"r":8,"c":1,"value":4}, {"r":5,"c":1,"value":1}, {"r":6,"c":1,"value":2}
            ]),
            false,
        )
        .unwrap();
        assert_eq!(ops.len(), 2);
        assert_eq!(
            ops[0],
            json!({"updateCells":{
                "start":{"sheetId":9,"rowIndex":4,"columnIndex":0},
                "fields":"userEnteredValue",
                "rows":[
                    {"values":[{"userEnteredValue":{"numberValue":1}}]},
                    {"values":[{"userEnteredValue":{"numberValue":2}}]}
                ]
            }})
        );
        assert_eq!(ops[1]["updateCells"]["start"]["rowIndex"], 7);
        for bad in [
            json!(0),
            json!(1.5),
            json!(100001),
            json!("3"),
            json!(null),
            json!({"formulaValue":"=1"}),
        ] {
            assert!(requests(json!([{"r":5,"c":1,"value":bad}]), false).is_err());
        }
        for restore in [false, true] {
            for bad in [
                json!([{"r":4,"c":1,"value":1}]),
                json!([{"r":100001,"c":1,"value":1}]),
                json!([{"r":5,"c":2,"value":1}]),
                json!([{"r":5,"c":1,"value":1},{"r":5,"c":1,"value":1}]),
                json!([{"r":5,"c":1,"value":"=ROW()"}]),
                json!([{"r":5,"c":1,"value":"Hồ sơ"}]),
            ] {
                assert!(requests(bad, restore).is_err());
            }
        }
    }

    #[test]
    fn restore_writes_typed_numbers_literal_numeric_text_and_clear_only() {
        let ops = requests(
            json!([
                {"r":5,"c":1,"value":" 007 "},{"r":6,"c":1,"value":null},
                {"r":7,"c":1,"value":0},{"r":8,"c":1,"value":" "}
            ]),
            true,
        )
        .unwrap();
        let update = &ops[0]["updateCells"];
        assert_eq!(update["fields"], "userEnteredValue");
        assert_eq!(
            update["rows"],
            json!([
                {"values":[{"userEnteredValue":{"stringValue":" 007 "}}]},
                {"values":[{}]},
                {"values":[{"userEnteredValue":{"numberValue":0}}]},
                {"values":[{"userEnteredValue":{"stringValue":" "}}]}
            ])
        );
    }
}
