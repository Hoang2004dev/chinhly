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

pub fn find_document_pair<'a>(
    source: &'a Path,
    folders: impl IntoIterator<Item = &'a Path>,
    extensions: &[&str],
) -> io::Result<PairMatch> {
    let Some(stem) = source.file_stem().and_then(OsStr::to_str) else {
        return Ok(PairMatch::Missing);
    };
    let stem = stem.to_lowercase();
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
        let mut found = None;
        for entry in entries {
            let entry = entry?;
            let path = entry.path();
            let Some(name) = path.file_stem().and_then(OsStr::to_str) else {
                continue;
            };
            if name.starts_with("~$") || name.to_lowercase() != stem {
                continue;
            }
            if !extensions.contains(&extension(&path).as_str()) || !entry.file_type()?.is_file() {
                continue;
            }
            if found.replace(path).is_some() {
                return Ok(PairMatch::Ambiguous);
            }
        }
        if let Some(path) = found {
            return Ok(PairMatch::Found(path));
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
}
