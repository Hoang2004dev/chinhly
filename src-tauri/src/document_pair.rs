use crate::workbook_io::extension;
use std::{
    collections::HashSet,
    ffi::OsStr,
    fs, io,
    path::{Path, PathBuf},
};

#[derive(Debug, PartialEq, Eq)]
pub enum PairMatch {
    Found(PathBuf),
    Missing,
    Ambiguous,
}

fn fold_vi_char(c: char) -> Option<char> {
    if ('\u{0300}'..='\u{036f}').contains(&c) {
        return None;
    }
    Some(match c {
        'á' | 'à' | 'ả' | 'ã' | 'ạ' | 'ă' | 'ắ' | 'ằ' | 'ẳ' | 'ẵ' | 'ặ' | 'â' | 'ấ' | 'ầ'
        | 'ẩ' | 'ẫ' | 'ậ' | 'Á' | 'À' | 'Ả' | 'Ã' | 'Ạ' | 'Ă' | 'Ắ' | 'Ằ' | 'Ẳ' | 'Ẵ'
        | 'Ặ' | 'Â' | 'Ấ' | 'Ầ' | 'Ẩ' | 'Ẫ' | 'Ậ' => 'a',
        'đ' | 'Đ' => 'd',
        'é' | 'è' | 'ẻ' | 'ẽ' | 'ẹ' | 'ê' | 'ế' | 'ề' | 'ể' | 'ễ' | 'ệ' | 'É' | 'È' | 'Ẻ'
        | 'Ẽ' | 'Ẹ' | 'Ê' | 'Ế' | 'Ề' | 'Ể' | 'Ễ' | 'Ệ' => 'e',
        'í' | 'ì' | 'ỉ' | 'ĩ' | 'ị' | 'Í' | 'Ì' | 'Ỉ' | 'Ĩ' | 'Ị' => 'i',
        'ó' | 'ò' | 'ỏ' | 'õ' | 'ọ' | 'ô' | 'ố' | 'ồ' | 'ổ' | 'ỗ' | 'ộ' | 'ơ' | 'ớ' | 'ờ'
        | 'ở' | 'ỡ' | 'ợ' | 'Ó' | 'Ò' | 'Ỏ' | 'Õ' | 'Ọ' | 'Ô' | 'Ố' | 'Ồ' | 'Ổ' | 'Ỗ'
        | 'Ộ' | 'Ơ' | 'Ớ' | 'Ờ' | 'Ở' | 'Ỡ' | 'Ợ' => 'o',
        'ú' | 'ù' | 'ủ' | 'ũ' | 'ụ' | 'ư' | 'ứ' | 'ừ' | 'ử' | 'ữ' | 'ự' | 'Ú' | 'Ù' | 'Ủ'
        | 'Ũ' | 'Ụ' | 'Ư' | 'Ứ' | 'Ừ' | 'Ử' | 'Ữ' | 'Ự' => 'u',
        'ý' | 'ỳ' | 'ỷ' | 'ỹ' | 'ỵ' | 'Ý' | 'Ỳ' | 'Ỷ' | 'Ỹ' | 'Ỵ' => 'y',
        other => other,
    })
}

fn fold_name(raw: &str) -> String {
    let mut out = String::with_capacity(raw.len());
    let mut prev_space = true;
    for c in raw.chars() {
        let Some(mapped) = fold_vi_char(c) else {
            continue;
        };
        for lc in mapped.to_lowercase() {
            if lc.is_whitespace() {
                if !prev_space {
                    out.push(' ');
                    prev_space = true;
                }
            } else {
                out.push(lc);
                prev_space = false;
            }
        }
    }
    if out.ends_with(' ') {
        out.pop();
    }
    out
}

fn contains_with_digit_boundary(haystack: &str, needle: &str) -> bool {
    if haystack.is_empty() || needle.is_empty() {
        return false;
    }
    let starts_digit = needle.chars().next().is_some_and(|c| c.is_ascii_digit());
    let ends_digit = needle.chars().next_back().is_some_and(|c| c.is_ascii_digit());
    for (idx, _) in haystack.match_indices(needle) {
        let before = haystack[..idx].chars().next_back();
        let after = haystack[idx + needle.len()..].chars().next();
        let ok_before = !starts_digit || !before.is_some_and(|c| c.is_ascii_digit());
        let ok_after = !ends_digit || !after.is_some_and(|c| c.is_ascii_digit());
        if ok_before && ok_after {
            return true;
        }
    }
    false
}

fn pick_unique(matches: impl Iterator<Item = PathBuf>) -> Option<PairMatch> {
    let mut found = None;
    for path in matches {
        if found.replace(path).is_some() {
            return Some(PairMatch::Ambiguous);
        }
    }
    found.map(PairMatch::Found)
}

pub fn find_document_pair<'a>(
    source: &'a Path,
    folders: impl IntoIterator<Item = &'a Path>,
    extensions: &[&str],
) -> io::Result<PairMatch> {
    let Some(stem) = source.file_stem().and_then(OsStr::to_str) else {
        return Ok(PairMatch::Missing);
    };
    let stem_lower = stem.to_lowercase();
    let stem_folded = fold_name(stem);
    let mut visited = HashSet::new();
    for folder in source.parent().into_iter().chain(folders) {
        if !visited.insert(folder) {
            continue;
        }
        let entries = match fs::read_dir(folder) {
            Ok(entries) => entries,
            Err(error) if error.kind() == io::ErrorKind::NotFound => continue,
            Err(error) => return Err(error),
        };
        let mut candidates = Vec::new();
        for entry in entries {
            let entry = entry?;
            let path = entry.path();
            let Some(name) = path.file_stem().and_then(OsStr::to_str) else {
                continue;
            };
            if name.starts_with("~$") {
                continue;
            }
            if !extensions.contains(&extension(&path).as_str()) || !entry.file_type()?.is_file() {
                continue;
            }
            candidates.push((name.to_lowercase(), fold_name(name), path));
        }
        if let Some(res) = pick_unique(
            candidates
                .iter()
                .filter(|(lower, _, _)| *lower == stem_lower)
                .map(|(_, _, p)| p.clone()),
        ) {
            return Ok(res);
        }
        if let Some(res) = pick_unique(
            candidates
                .iter()
                .filter(|(_, folded, _)| !stem_folded.is_empty() && *folded == stem_folded)
                .map(|(_, _, p)| p.clone()),
        ) {
            return Ok(res);
        }
        if let Some(res) = pick_unique(
            candidates
                .iter()
                .filter(|(_, folded, _)| contains_with_digit_boundary(folded, &stem_folded))
                .map(|(_, _, p)| p.clone()),
        ) {
            return Ok(res);
        }
        if let Some(res) = pick_unique(
            candidates
                .iter()
                .filter(|(_, folded, _)| contains_with_digit_boundary(&stem_folded, folded))
                .map(|(_, _, p)| p.clone()),
        ) {
            return Ok(res);
        }
    }
    Ok(PairMatch::Missing)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn pairs_both_ways_by_name_and_supported_extension() {
        let folder = tempfile::tempdir().unwrap();
        let excel = folder.path().join("Hồ Sơ.01.XLSM");
        let pdf = folder.path().join("hồ sơ.01.PDF");
        fs::write(&excel, []).unwrap();
        fs::write(&pdf, []).unwrap();
        fs::write(folder.path().join("hồ sơ.01.xls"), []).unwrap();

        assert_eq!(
            find_document_pair(&excel, [], &["pdf"]).unwrap(),
            PairMatch::Found(pdf.clone()),
        );
        assert_eq!(
            find_document_pair(&pdf, [], &["xlsx", "xlsm"]).unwrap(),
            PairMatch::Found(excel),
        );
    }

    #[test]
    fn prefers_the_source_folder_and_uses_fallback_folders_in_order() {
        let source_folder = tempfile::tempdir().unwrap();
        let active_folder = tempfile::tempdir().unwrap();
        let selected_folder = tempfile::tempdir().unwrap();
        let folders = [active_folder.path(), selected_folder.path()];
        let excel = source_folder.path().join("01.xlsx");
        let local_pdf = source_folder.path().join("01.pdf");
        let active_pdf = active_folder.path().join("01.pdf");
        let selected_pdf = selected_folder.path().join("01.pdf");
        fs::write(&selected_pdf, []).unwrap();
        fs::write(&active_pdf, []).unwrap();
        fs::write(&local_pdf, []).unwrap();

        for pdf in [local_pdf, active_pdf, selected_pdf] {
            assert_eq!(
                find_document_pair(&excel, folders, &["pdf"]).unwrap(),
                PairMatch::Found(pdf.clone()),
            );
            fs::remove_file(pdf).unwrap();
        }
        assert_eq!(
            find_document_pair(&excel, folders, &["pdf"]).unwrap(),
            PairMatch::Missing,
        );
    }

    #[test]
    fn refuses_ambiguous_pairs_and_ignores_directories_and_nested_files() {
        let folder = tempfile::tempdir().unwrap();
        let path = folder.path();
        let pdf = path.join("01.pdf");
        fs::create_dir(path.join("01.xlsx")).unwrap();
        fs::write(path.join("01.xlsx/01.xlsx"), []).unwrap();
        fs::write(path.join("~$01.xlsx"), []).unwrap();
        assert_eq!(
            find_document_pair(&pdf, [], &["xlsx", "xlsm"]).unwrap(),
            PairMatch::Missing,
        );

        fs::write(path.join("02.xlsx"), []).unwrap();
        fs::write(path.join("02.xlsm"), []).unwrap();
        assert_eq!(
            find_document_pair(&path.join("02.pdf"), [], &["xlsx", "xlsm"]).unwrap(),
            PairMatch::Ambiguous,
        );
    }

    #[test]
    fn pairs_relatively_by_substring_with_digit_boundaries() {
        let folder = tempfile::tempdir().unwrap();
        let path = folder.path();
        let excel = path.join("104-294.xlsx");
        let pdf_box = path.join("Hộp 104-294.pdf");
        let pdf_extra_digit = path.join("104-2940.pdf");
        fs::write(&excel, []).unwrap();
        fs::write(&pdf_box, []).unwrap();
        fs::write(&pdf_extra_digit, []).unwrap();

        assert_eq!(
            find_document_pair(&excel, [], &["pdf"]).unwrap(),
            PairMatch::Found(pdf_box.clone()),
        );
        assert_eq!(
            find_document_pair(&pdf_box, [], &["xlsx", "xlsm"]).unwrap(),
            PairMatch::Found(excel.clone()),
        );

        let wrapped = path.join("asdsa104-294dsf.pdf");
        fs::write(&wrapped, []).unwrap();
        assert_eq!(
            find_document_pair(&excel, [], &["pdf"]).unwrap(),
            PairMatch::Ambiguous,
        );
        fs::remove_file(&pdf_box).unwrap();
        assert_eq!(
            find_document_pair(&excel, [], &["pdf"]).unwrap(),
            PairMatch::Found(wrapped.clone()),
        );
        assert_eq!(
            find_document_pair(&wrapped, [], &["xlsx", "xlsm"]).unwrap(),
            PairMatch::Found(excel),
        );
    }
}
