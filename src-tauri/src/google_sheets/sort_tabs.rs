//! Reorder visible tabs in one batch while retaining every hidden tab's slot.
use super::{catalog::sheet_number, CatalogTab, GoogleSheetsApi};
use crate::gsheet_model::{map_spreadsheet_info, parse_sheet_url, GSheetInfo};
use serde::Deserialize;
use serde_json::{json, Value};
use std::collections::{HashMap, HashSet};

#[derive(Clone, Copy, Debug, Deserialize, PartialEq, Eq)]
struct Tab<'a> {
    #[serde(default, rename = "sheetId")]
    id: i32,
    title: &'a str,
    #[serde(default)]
    hidden: bool,
}

fn tab_order<'a>(book: &str, data: &'a mut Value) -> Result<Vec<Tab<'a>>, String> {
    if data["spreadsheetId"].as_str() != Some(book) {
        return Err("Google trả về bảng tính không đúng yêu cầu.".into());
    }
    let sheets = data["sheets"]
        .as_array_mut()
        .ok_or("Thiếu danh sách tab.")?;
    let index = |s: &Value| s["properties"].get("index").map_or(Some(0), Value::as_u64);
    sheets.sort_unstable_by_key(index);
    let mut ids = HashSet::new();
    let mut tabs = Vec::with_capacity(sheets.len());
    for (i, sheet) in sheets.iter().enumerate() {
        let tab =
            Tab::deserialize(&sheet["properties"]).map_err(|_| "Thông tin tab không hợp lệ.")?;
        if index(sheet) != Some(i as u64)
            || tab.id < 0
            || !ids.insert(tab.id)
            || tab.title.is_empty()
        {
            return Err("Mã, vị trí hoặc tên tab không hợp lệ.".into());
        }
        tabs.push(tab);
    }
    Ok(tabs)
}

fn target_order<'a>(
    tabs: &[Tab<'a>],
    expected: &[CatalogTab],
    ordered_ids: &[String],
) -> Result<Vec<Tab<'a>>, String> {
    let visible = tabs.iter().filter(|t| !t.hidden);
    if !visible
        .clone()
        .map(|t| (t.id.to_string(), t.title))
        .eq(expected.iter().map(|t| (t.id.clone(), t.name.as_str())))
    {
        return Err(
            "STALE_TABS: Danh sách tab đã thay đổi. Hãy tải lại và xem trước lần nữa.".into(),
        );
    }
    let mut remaining: HashMap<_, _> = visible.map(|t| (t.id, *t)).collect();
    let invalid = "Thứ tự mới phải chứa đúng mỗi tab hiển thị một lần.";
    if remaining.is_empty() || ordered_ids.len() != remaining.len() {
        return Err(invalid.into());
    }
    let mut target = tabs.to_vec();
    for (slot, id) in target.iter_mut().filter(|t| !t.hidden).zip(ordered_ids) {
        *slot = remaining.remove(&sheet_number(id)?).ok_or(invalid)?;
    }
    Ok(target)
}

fn move_requests(tabs: &[Tab], target: &[Tab]) -> Vec<Value> {
    let mut order: Vec<_> = tabs.iter().map(|t| t.id).collect();
    let mut requests = Vec::new();
    let mut index = 0;
    // Leave already matching tabs (including all hidden ones) as anchors.
    // Insert each other tab immediately after its predecessor in the new order.
    for (original, desired) in tabs.iter().zip(target) {
        let id = desired.id;
        let from = order
            .iter()
            .position(|&n| n == id)
            .expect("validated permutation");
        if original.id == id || from == index || from + 1 == index {
            index = from + 1;
            continue;
        }
        requests.push(json!({"updateSheetProperties": {
            "properties": {"sheetId": id, "index": index}, "fields": "index"
        }}));
        // Sheets interprets index before removal, then uses the resulting
        // order for the next request in the batch.
        let to = index - usize::from(from < index);
        order.remove(from);
        order.insert(to, id);
        index = to + 1;
    }
    debug_assert!(order.iter().copied().eq(target.iter().map(|t| t.id)));
    requests
}

fn verify_order(book: &str, mut data: Value, target: &[Tab]) -> Result<GSheetInfo, String> {
    if tab_order(book, &mut data)? != target {
        return Err("Thứ tự hoặc thông tin tab trên Google Sheets khác bản xem trước.".into());
    }
    map_spreadsheet_info(&data, None)
}

impl GoogleSheetsApi {
    pub async fn sort_tabs(
        &self,
        book: &str,
        expected: &[CatalogTab],
        ordered_ids: &[String],
    ) -> Result<GSheetInfo, String> {
        if parse_sheet_url(book)?.spreadsheet_id != book {
            return Err("Mã bảng tính không hợp lệ.".into());
        }
        let mut before = self.spreadsheet_metadata(book).await?;
        let tabs = tab_order(book, &mut before)?;
        let target = target_order(&tabs, expected, ordered_ids)?;
        let requests = move_requests(&tabs, &target);
        if requests.is_empty() {
            return map_spreadsheet_info(&before, None);
        }
        if let Err(e) = self.write_catalog(book, requests).await {
            if !e.starts_with("OUTCOME_UNKNOWN:") {
                return Err(e);
            }
        }
        // A lost acknowledgement does not justify replaying relative moves.
        self.spreadsheet_metadata(book).await
            .and_then(|data| verify_order(book, data, &target))
            .map_err(|e| format!("OUTCOME_UNKNOWN: Chưa xác nhận được thứ tự tab. Hãy tải lại Google Sheet để kiểm tra. ({e})"))
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn metadata() -> Value {
        json!({"spreadsheetId":"book", "sheets":[
            {"properties":{"sheetId":8, "title":"DM", "index":2, "tabColor":{"red":1}}},
            {"properties":{"sheetId":4, "title":"Ẩn", "index":1, "hidden":true}},
            {"properties":{"title":"2-3"}}
        ]})
    }

    fn preview() -> Vec<CatalogTab> {
        serde_json::from_value(json!([{"id":"0","name":"2-3"},{"id":"8","name":"DM"}])).unwrap()
    }

    #[test]
    fn checks_preview_and_rejects_duplicate_missing_or_hidden_ids() {
        let mut data = metadata();
        let tabs = tab_order("book", &mut data).unwrap();
        let mut expected = preview();
        let unchanged = target_order(&tabs, &expected, &["0".into(), "8".into()]).unwrap();
        assert!(move_requests(&tabs, &unchanged).is_empty());
        for ids in [
            vec!["0"],
            vec!["8", "8"],
            vec!["0", "4"],
            vec!["9", "8"],
            vec!["00", "8"],
        ] {
            let ids: Vec<_> = ids.into_iter().map(String::from).collect();
            assert!(target_order(&tabs, &expected, &ids).is_err());
        }
        let ids = ["8".into(), "0".into()];
        expected.reverse();
        assert!(target_order(&tabs, &expected, &ids)
            .unwrap_err()
            .starts_with("STALE_TABS:"));
        expected.reverse();
        expected[0].name = "Đã đổi".into();
        assert!(target_order(&tabs, &expected, &ids)
            .unwrap_err()
            .starts_with("STALE_TABS:"));
    }

    #[test]
    fn verifies_full_order_including_hidden_tabs_and_returns_current_colors() {
        let mut before = metadata();
        let tabs = tab_order("book", &mut before).unwrap();
        let target = target_order(&tabs, &preview(), &["8".into(), "0".into()]).unwrap();
        assert_eq!(target[1], tabs[1]);
        assert_eq!(target[0].id, 8);
        assert!(verify_order("book", metadata(), &target).is_err());
        let mut after = metadata();
        after["sheets"][0]["properties"]["index"] = json!(0);
        after["sheets"][2]["properties"]["index"] = json!(2);
        let info = verify_order("book", after.clone(), &target).unwrap();
        assert_eq!(info.sheets.len(), 2);
        assert_eq!(info.sheets[0].color, "#FF0000");
        assert_eq!(info.sheets[1].id, "0");
        after["sheets"][1]["properties"]["index"] = json!(2);
        after["sheets"][2]["properties"]["index"] = json!(1);
        assert!(verify_order("book", after, &target).is_err());
    }

    #[test]
    fn every_permutation_uses_index_only_and_skips_unchanged_slots() {
        fn check<'a>(tabs: &[Tab<'a>], target: &mut [Tab<'a>], start: usize) {
            if start < tabs.len() {
                for i in start..tabs.len() {
                    target.swap(start, i);
                    check(tabs, target, start + 1);
                    target.swap(start, i);
                }
                return;
            }
            let mut actual = tabs.to_vec();
            for request in move_requests(tabs, target) {
                let update = &request["updateSheetProperties"];
                assert_eq!(update["fields"], "index");
                let props = &update["properties"];
                let index = props["index"].as_u64().unwrap() as usize;
                let from = actual
                    .iter()
                    .position(|t| t.id == props["sheetId"])
                    .unwrap();
                let tab = actual.remove(from);
                assert_ne!(target[tab.id as usize], tab);
                actual.insert(if from < index { index - 1 } else { index }, tab);
            }
            assert_eq!(actual, target);
        }
        let tabs: Vec<_> = (0..6)
            .map(|id| Tab {
                id,
                title: "X",
                hidden: false,
            })
            .collect();
        check(&tabs, &mut tabs.clone(), 0);
    }
}
