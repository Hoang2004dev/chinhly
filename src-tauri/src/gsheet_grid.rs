use crate::gsheet_model::GSheetMerge;
use serde::Deserialize;
use serde_json::{json, Map, Value};

#[derive(Debug, Deserialize)]
#[serde(rename_all = "lowercase")]
pub enum Axis {
    Rows,
    Cols,
}

impl Axis {
    fn name(&self) -> &'static str {
        match self {
            Self::Rows => "ROWS",
            Self::Cols => "COLUMNS",
        }
    }

    fn range(&self, sheet: i32, start: i32, count: i32) -> Result<Value, String> {
        let first = start
            .checked_sub(1)
            .filter(|n| *n >= 0)
            .ok_or("Vị trí hàng/cột không hợp lệ.")?;
        let end = first
            .checked_add(count)
            .filter(|n| *n > first)
            .ok_or("Số hàng/cột không hợp lệ.")?;
        Ok(
            json!({"sheetId": sheet, "dimension": self.name(), "startIndex": first, "endIndex": end}),
        )
    }
}

#[derive(Debug, Deserialize)]
#[serde(
    tag = "kind",
    rename_all = "lowercase",
    rename_all_fields = "camelCase",
    deny_unknown_fields
)]
pub enum GridOperation {
    Format {
        range: GSheetMerge,
        format: Map<String, Value>,
    },
    Note {
        range: GSheetMerge,
        note: Option<String>,
    },
    InsertComment {
        r: u32,
        c: u32,
        content: String,
    },
    AddCommentReply {
        comment_id: String,
        content: Option<String>,
        action: Option<String>,
    },
    UpdateCommentPost {
        comment_id: String,
        post_id: String,
        content: String,
    },
    DeleteComment {
        comment_id: String,
    },
    DeleteCommentReply {
        comment_id: String,
        post_id: String,
    },
    Merge {
        range: GSheetMerge,
    },
    Unmerge {
        range: GSheetMerge,
    },
    Insert {
        axis: Axis,
        start: i32,
        count: i32,
        #[serde(default)]
        inherit_before: bool,
    },
    Append {
        axis: Axis,
        count: i32,
    },
    Delete {
        axis: Axis,
        start: i32,
        count: i32,
    },
    Resize {
        axis: Axis,
        start: i32,
        count: i32,
        pixels: i32,
    },
    Autofit {
        axis: Axis,
        start: i32,
        count: i32,
    },
    Hidden {
        axis: Axis,
        start: i32,
        count: i32,
        hidden: bool,
    },
    Move {
        axis: Axis,
        start: i32,
        count: i32,
        dest: i32,
    },
}

pub(crate) fn grid_range(sheet: i32, range: &GSheetMerge) -> Result<Value, String> {
    if range.r1 == 0
        || range.c1 == 0
        || range.r2 < range.r1
        || range.c2 < range.c1
        || range.r2 > i32::MAX as u32
        || range.c2 > i32::MAX as u32
    {
        return Err("Vùng ô không hợp lệ.".into());
    }
    Ok(
        json!({"sheetId": sheet, "startRowIndex": range.r1 - 1, "endRowIndex": range.r2,
                "startColumnIndex": range.c1 - 1, "endColumnIndex": range.c2}),
    )
}

pub(crate) fn rgb_style(value: &Value) -> Result<Value, String> {
    if value.get("themeColor").is_some() || value.get("rgbColor").is_some() {
        return Ok(value.clone());
    }
    let hex = value
        .as_str()
        .and_then(|s| s.strip_prefix('#'))
        .filter(|s| s.len() == 6 && s.bytes().all(|c| c.is_ascii_hexdigit()))
        .ok_or("Mã màu ô không hợp lệ.")?;
    let color = u32::from_str_radix(hex, 16).map_err(|_| "Mã màu ô không hợp lệ.")?;
    let channel = |shift: u32| f64::from((color >> shift) & 255) / 255.0;
    Ok(json!({"rgbColor": {"red":channel(16), "green":channel(8), "blue":channel(0)}}))
}

pub(crate) fn format_request(range: Value, patch: &Map<String, Value>) -> Result<Value, String> {
    let mut format = json!({});
    let mut fields = Vec::new();
    for (key, value) in patch {
        let (nested, name) = match key.as_str() {
            "font" => (true, "fontFamily"),
            "size" => (true, "fontSize"),
            "bold" | "italic" | "underline" => (true, key.as_str()),
            "color" => (true, "foregroundColorStyle"),
            "fill" => (false, "backgroundColorStyle"),
            "align" => (false, "horizontalAlignment"),
            "valign" => (false, "verticalAlignment"),
            "wrap" if patch.contains_key("wrapMode") => continue,
            "wrap" | "wrapMode" => (false, "wrapStrategy"),
            _ => return Err(format!("Thuộc tính định dạng không hỗ trợ: {key}.")),
        };
        let prefix = if nested {
            "userEnteredFormat.textFormat"
        } else {
            "userEnteredFormat"
        };
        fields.push(format!("{prefix}.{name}"));
        let target = if nested {
            format
                .as_object_mut()
                .unwrap()
                .entry("textFormat")
                .or_insert_with(|| json!({}))
        } else {
            &mut format
        };
        if key == "color" || key == "fill" {
            let legacy = if nested {
                "foregroundColor"
            } else {
                "backgroundColor"
            };
            if let Some(previous) = value.get("legacyColor") {
                fields.push(format!("{prefix}.{legacy}"));
                target[legacy] = previous.clone();
                if let Some(style) = value.get("colorStyle") {
                    target[name] = rgb_style(style)?;
                }
                continue;
            } else if value.is_null() {
                fields.push(format!("{prefix}.{legacy}"));
            }
        }
        if value.is_null() {
            continue;
        }
        let encoded = match key.as_str() {
            "color" | "fill" => rgb_style(value)?,
            "font" => json!(value
                .as_str()
                .filter(|s| !s.trim().is_empty())
                .ok_or("Tên phông chữ không hợp lệ.")?),
            "size" => {
                let size = value
                    .as_f64()
                    .filter(|s| s.fract() == 0.0 && *s >= 1.0 && *s <= f64::from(i32::MAX))
                    .ok_or("Cỡ chữ trên Google Sheet phải là số nguyên dương.")?;
                json!(size as i32)
            }
            "bold" | "italic" | "underline" => {
                json!(value.as_bool().ok_or("Kiểu chữ không hợp lệ.")?)
            }
            "align" => json!(match value.as_str() {
                Some("left") => "LEFT",
                Some("center") => "CENTER",
                Some("right") => "RIGHT",
                _ => return Err("Căn ngang không hợp lệ.".into()),
            }),
            "valign" => json!(match value.as_str() {
                Some("top") => "TOP",
                Some("center") => "MIDDLE",
                Some("bottom") => "BOTTOM",
                _ => return Err("Căn dọc không hợp lệ.".into()),
            }),
            "wrapMode" => json!(match value.as_str() {
                Some("wrap") => "WRAP",
                Some("legacyWrap") => "LEGACY_WRAP",
                Some("clip") => "CLIP",
                Some("overflow") => "OVERFLOW_CELL",
                _ => return Err("Chế độ ngắt dòng không hợp lệ.".into()),
            }),
            "wrap" => json!(if value.as_bool().ok_or("Chế độ ngắt dòng không hợp lệ.")?
            {
                "WRAP"
            } else {
                "OVERFLOW_CELL"
            }),
            _ => unreachable!(),
        };
        target[name] = encoded;
    }
    if fields.is_empty() {
        return Err("Chưa chọn thuộc tính định dạng.".into());
    }
    Ok(
        json!({"repeatCell": {"range": range, "cell": {"userEnteredFormat":format}, "fields": fields.join(",")}}),
    )
}

impl GridOperation {
    pub fn request(&self, sheet: i32) -> Result<Value, String> {
        use GridOperation::*;
        Ok(match self {
            Format { range, format } => format_request(grid_range(sheet, range)?, format)?,
            Note { range, note } => {
                let text = note.as_deref().filter(|s| !s.trim().is_empty());
                let cell = match text {
                    Some(v) => json!({ "note": v }),
                    None => json!({}),
                };
                json!({
                    "repeatCell": {
                        "range": grid_range(sheet, range)?,
                        "cell": cell,
                        "fields": "note"
                    }
                })
            }
            InsertComment { r, c, content } => {
                if *r == 0 || *c == 0 || *r > i32::MAX as u32 || *c > i32::MAX as u32 {
                    return Err("Vị trí ô không hợp lệ.".into());
                }
                if content.trim().is_empty() || content.len() > 2048 {
                    return Err("Nội dung cmt không hợp lệ hoặc vượt quá 2.048 byte.".into());
                }
                json!({
                    "insertComment": {
                        "content": content,
                        "coordinate": { "sheetId": sheet, "rowIndex": r - 1, "columnIndex": c - 1 }
                    }
                })
            }
            AddCommentReply {
                comment_id,
                content,
                action,
            } => {
                if comment_id.trim().is_empty() {
                    return Err("Thiếu mã bình luận.".into());
                }
                let mut post = Map::new();
                if let Some(act) = action.as_deref().filter(|s| !s.is_empty()) {
                    if !matches!(act, "RESOLVE" | "REOPEN") {
                        return Err("Hành động bình luận không hợp lệ.".into());
                    }
                    post.insert("commentAction".into(), json!(act));
                    if let Some(txt) = content.as_deref().filter(|s| !s.trim().is_empty()) {
                        if txt.len() > 2048 {
                            return Err("Nội dung trả lời vượt quá 2.048 byte.".into());
                        }
                        post.insert("content".into(), json!(txt));
                    }
                } else {
                    let txt = content.as_deref().unwrap_or("");
                    if txt.trim().is_empty() || txt.len() > 2048 {
                        return Err("Nội dung trả lời không hợp lệ hoặc vượt quá 2.048 byte.".into());
                    }
                    post.insert("content".into(), json!(txt));
                }
                json!({
                    "addCommentReply": {
                        "commentId": comment_id,
                        "post": Value::Object(post)
                    }
                })
            }
            UpdateCommentPost {
                comment_id,
                post_id,
                content,
            } => {
                if comment_id.trim().is_empty() || post_id.trim().is_empty() {
                    return Err("Thiếu mã bình luận hoặc bài viết.".into());
                }
                if content.trim().is_empty() || content.len() > 2048 {
                    return Err("Nội dung cmt không hợp lệ hoặc vượt quá 2.048 byte.".into());
                }
                json!({
                    "updateCommentPost": {
                        "commentId": comment_id,
                        "postId": post_id,
                        "content": content
                    }
                })
            }
            DeleteComment { comment_id } => {
                if comment_id.trim().is_empty() {
                    return Err("Thiếu mã bình luận.".into());
                }
                json!({ "deleteComment": { "commentId": comment_id } })
            }
            DeleteCommentReply { comment_id, post_id } => {
                if comment_id.trim().is_empty() || post_id.trim().is_empty() {
                    return Err("Thiếu mã bình luận hoặc phản hồi.".into());
                }
                json!({
                    "deleteCommentReply": {
                        "commentId": comment_id,
                        "postId": post_id
                    }
                })
            }
            Merge { range } => {
                json!({"mergeCells":{"range":grid_range(sheet, range)?, "mergeType":"MERGE_ALL"}})
            }
            Unmerge { range } => json!({"unmergeCells":{"range":grid_range(sheet, range)?}}),
            Insert {
                axis,
                start,
                count,
                inherit_before,
            } => {
                if *start == 1 && *inherit_before {
                    return Err("Không có hàng/cột phía trước để sao chép định dạng.".into());
                }
                json!({"insertDimension":{"range":axis.range(sheet, *start, *count)?, "inheritFromBefore":inherit_before}})
            }
            Append { axis, count } => {
                if *count <= 0 {
                    return Err("Số hàng/cột không hợp lệ.".into());
                }
                json!({"appendDimension":{"sheetId":sheet, "dimension":axis.name(), "length":count}})
            }
            Delete { axis, start, count } => {
                json!({"deleteDimension":{"range":axis.range(sheet, *start, *count)?}})
            }
            Resize {
                axis,
                start,
                count,
                pixels,
            } => {
                if *pixels < 1 {
                    return Err("Kích thước hàng/cột không hợp lệ.".into());
                }
                json!({"updateDimensionProperties":{"range":axis.range(sheet, *start, *count)?, "properties":{"pixelSize":pixels}, "fields":"pixelSize"}})
            }
            Autofit { axis, start, count } => {
                json!({"autoResizeDimensions":{"dimensions":axis.range(sheet, *start, *count)?}})
            }
            Hidden {
                axis,
                start,
                count,
                hidden,
            } => {
                json!({"updateDimensionProperties":{"range":axis.range(sheet, *start, *count)?, "properties":{"hiddenByUser":hidden}, "fields":"hiddenByUser"}})
            }
            Move {
                axis,
                start,
                count,
                dest,
            } => {
                let source = axis.range(sheet, *start, *count)?;
                let destination_index = dest
                    .checked_sub(1)
                    .filter(|n| *n >= 0)
                    .ok_or("Vị trí đích không hợp lệ.")?;
                if *dest >= *start && *dest <= start.saturating_add(*count) {
                    return Err("Vị trí đích trùng với vị trí hiện tại.".into());
                }
                json!({"moveDimension":{"source":source, "destinationIndex":destination_index}})
            }
        })
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn request(operation: Value) -> Result<Value, String> {
        serde_json::from_value::<GridOperation>(operation)
            .unwrap()
            .request(42)
    }

    #[test]
    fn applies_only_selected_properties_with_one_based_ranges() {
        let range = json!({"r1":1,"c1":3,"r2":5,"c2":4});
        let payload = request(json!({"kind":"format","range":range,
            "format":{"bold":false,"wrapMode":"clip","fill":"#FF0080","color":{"themeColor":"ACCENT5"}}
        })).unwrap();
        let repeat = &payload["repeatCell"];
        assert_eq!(
            repeat["range"],
            json!({"sheetId":42,"startRowIndex":0,"endRowIndex":5,"startColumnIndex":2,"endColumnIndex":4})
        );
        assert_eq!(
            repeat["cell"]["userEnteredFormat"],
            json!({
                "textFormat":{"bold":false,"foregroundColorStyle":{"themeColor":"ACCENT5"}},
                "backgroundColorStyle":{"rgbColor":{"red":1.0,"green":0.0,"blue":128.0/255.0}},
                "wrapStrategy":"CLIP"
            })
        );
        assert_eq!(repeat["fields"], "userEnteredFormat.textFormat.bold,userEnteredFormat.textFormat.foregroundColorStyle,userEnteredFormat.backgroundColorStyle,userEnteredFormat.wrapStrategy");
        let reset = request(
            json!({"kind":"format","range":range,"format":{"bold":null,"fill":{"legacyColor":{}}}}),
        )
        .unwrap();
        assert_eq!(
            reset["repeatCell"]["cell"]["userEnteredFormat"],
            json!({"textFormat":{},"backgroundColor":{}})
        );
        assert_eq!(reset["repeatCell"]["fields"], "userEnteredFormat.textFormat.bold,userEnteredFormat.backgroundColorStyle,userEnteredFormat.backgroundColor");
        assert!(request(json!({"kind":"format","range":range,"format":{"other":true}})).is_err());
        assert!(request(json!({"kind":"format","range":range,"format":{"color":"#ééé"}})).is_err());
    }

    #[test]
    fn clearing_fill_resets_both_background_fields_and_preserves_cell_content() {
        let payload = request(
            json!({"kind":"format", "range":{"r1":5,"r2":5,"c1":8,"c2":8},
            "format":{"fill":null}}),
        )
        .unwrap();
        let repeat = &payload["repeatCell"];
        assert_eq!(repeat["cell"], json!({"userEnteredFormat":{}}));
        assert_eq!(
            repeat["fields"],
            "userEnteredFormat.backgroundColorStyle,userEnteredFormat.backgroundColor"
        );
    }

    #[test]
    fn dimensions_merge_and_autofit_target_only_the_requested_range() {
        let range = json!({"sheetId":42,"dimension":"COLUMNS","startIndex":1,"endIndex":4});
        let resize =
            request(json!({"kind":"resize","axis":"cols","start":2,"count":3,"pixels":84}))
                .unwrap();
        assert_eq!(
            resize,
            json!({"updateDimensionProperties":{"range":range,"properties":{"pixelSize":84},"fields":"pixelSize"}})
        );
        let fit = request(json!({"kind":"autofit","axis":"cols","start":2,"count":3})).unwrap();
        assert_eq!(fit, json!({"autoResizeDimensions":{"dimensions":range}}));
        let insert = request(
            json!({"kind":"insert","axis":"cols","start":2,"count":3,"inheritBefore":true}),
        )
        .unwrap();
        assert_eq!(
            insert,
            json!({"insertDimension":{"range":range,"inheritFromBefore":true}})
        );
        assert!(request(
            json!({"kind":"insert","axis":"cols","start":1,"count":3,"inheritBefore":true})
        )
        .is_err());
        assert!(
            request(json!({"kind":"delete","axis":"rows","start":2147483647,"count":2})).is_err()
        );
        assert!(request(json!({"kind":"merge","range":{"r1":0,"c1":1,"r2":1,"c2":2}})).is_err());
        let merge = request(json!({"kind":"merge","range":{"r1":1,"c1":1,"r2":1,"c2":2}})).unwrap();
        let unmerge =
            request(json!({"kind":"unmerge","range":{"r1":1,"c1":1,"r2":1,"c2":2}})).unwrap();
        assert_eq!(
            merge["mergeCells"]["range"],
            unmerge["unmergeCells"]["range"]
        );
        assert_eq!(merge["mergeCells"]["mergeType"], "MERGE_ALL");
    }

    #[test]
    fn hidden_and_move_dimensions_emit_google_sheets_requests() {
        let range = json!({"sheetId":42,"dimension":"COLUMNS","startIndex":1,"endIndex":3});
        let hide = request(json!({"kind":"hidden","axis":"cols","start":2,"count":2,"hidden":true}))
            .unwrap();
        assert_eq!(
            hide,
            json!({"updateDimensionProperties":{"range":range,"properties":{"hiddenByUser":true},"fields":"hiddenByUser"}})
        );
        let show = request(json!({"kind":"hidden","axis":"cols","start":2,"count":2,"hidden":false}))
            .unwrap();
        assert_eq!(
            show,
            json!({"updateDimensionProperties":{"range":range,"properties":{"hiddenByUser":false},"fields":"hiddenByUser"}})
        );
        let mv = request(json!({"kind":"move","axis":"cols","start":2,"count":2,"dest":6}))
            .unwrap();
        assert_eq!(
            mv,
            json!({"moveDimension":{"source":range,"destinationIndex":5}})
        );
        let mv_row = request(json!({"kind":"move","axis":"rows","start":4,"count":1,"dest":1}))
            .unwrap();
        assert_eq!(
            mv_row,
            json!({"moveDimension":{"source":{"sheetId":42,"dimension":"ROWS","startIndex":3,"endIndex":4},"destinationIndex":0}})
        );
        assert!(request(json!({"kind":"move","axis":"cols","start":2,"count":2,"dest":2})).is_err());
        assert!(request(json!({"kind":"move","axis":"cols","start":2,"count":2,"dest":3})).is_err());
        assert!(request(json!({"kind":"move","axis":"cols","start":2,"count":2,"dest":4})).is_err());
        assert!(request(json!({"kind":"move","axis":"cols","start":2,"count":2,"dest":0})).is_err());
    }

    #[test]
    fn note_operation_sets_and_clears_cell_note_on_target_range() {
        let set_op = request(json!({"kind":"note","range":{"r1":2,"c1":3,"r2":2,"c2":3},"note":"Kiem tra lai"})).unwrap();
        assert_eq!(
            set_op,
            json!({
                "repeatCell": {
                    "range": {"sheetId":42,"startRowIndex":1,"endRowIndex":2,"startColumnIndex":2,"endColumnIndex":3},
                    "cell": {"note":"Kiem tra lai"},
                    "fields": "note"
                }
            })
        );
        let clear_op = request(json!({"kind":"note","range":{"r1":2,"c1":3,"r2":2,"c2":3},"note":null})).unwrap();
        assert_eq!(clear_op["repeatCell"]["cell"], json!({}));
        assert_eq!(clear_op["repeatCell"]["fields"], "note");
    }

    #[test]
    fn comment_thread_operations_emit_google_sheets_requests() {
        let ins = request(json!({"kind":"insertcomment","r":3,"c":2,"content":"Kiem tra"})).unwrap();
        assert_eq!(ins, json!({"insertComment":{"content":"Kiem tra","coordinate":{"sheetId":42,"rowIndex":2,"columnIndex":1}}}));

        let resolve = request(json!({"kind":"addcommentreply","commentId":"c1","action":"RESOLVE"})).unwrap();
        assert_eq!(resolve, json!({"addCommentReply":{"commentId":"c1","post":{"commentAction":"RESOLVE"}}}));

        let reply = request(json!({"kind":"addcommentreply","commentId":"c1","content":"Da sua"})).unwrap();
        assert_eq!(reply, json!({"addCommentReply":{"commentId":"c1","post":{"content":"Da sua"}}}));

        let upd = request(json!({"kind":"updatecommentpost","commentId":"c1","postId":"p1","content":"Moi"})).unwrap();
        assert_eq!(upd, json!({"updateCommentPost":{"commentId":"c1","postId":"p1","content":"Moi"}}));

        let del = request(json!({"kind":"deletecomment","commentId":"c1"})).unwrap();
        assert_eq!(del, json!({"deleteComment":{"commentId":"c1"}}));

        let del_rep = request(json!({"kind":"deletecommentreply","commentId":"c1","postId":"p2"})).unwrap();
        assert_eq!(del_rep, json!({"deleteCommentReply":{"commentId":"c1","postId":"p2"}}));

        assert!(request(json!({"kind":"insertcomment","r":1,"c":1,"content":"  "})).is_err());
    }
}
