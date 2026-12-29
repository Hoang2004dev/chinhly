use crate::workbook_io::extension;
use std::{
    cmp::Ordering,
    fs,
    io,
    path::{Path, PathBuf},
};

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct DiscoveredPdf {
    pub path: PathBuf,
    pub name: String,
    pub size: u64,
}

/// Natural comparison so "2.pdf" sorts before "10.pdf" (case-insensitive on ASCII).
pub fn natural_cmp(a: &str, b: &str) -> Ordering {
    let mut ai = a.chars().peekable();
    let mut bi = b.chars().peekable();

    loop {
        match (ai.peek(), bi.peek()) {
            (None, None) => return Ordering::Equal,
            (None, Some(_)) => return Ordering::Less,
            (Some(_), None) => return Ordering::Greater,
            (Some(&ac), Some(&bc)) if ac.is_ascii_digit() && bc.is_ascii_digit() => {
                let mut a_digits = String::new();
                while let Some(&c) = ai.peek() {
                    if !c.is_ascii_digit() {
                        break;
                    }
                    a_digits.push(c);
                    ai.next();
                }
                let mut b_digits = String::new();
                while let Some(&c) = bi.peek() {
                    if !c.is_ascii_digit() {
                        break;
                    }
                    b_digits.push(c);
                    bi.next();
                }
                let a_trim = a_digits.trim_start_matches('0');
                let b_trim = b_digits.trim_start_matches('0');
                let ord = a_trim
                    .len()
                    .cmp(&b_trim.len())
                    .then_with(|| a_trim.cmp(b_trim))
                    .then_with(|| a_digits.len().cmp(&b_digits.len()));
                if ord != Ordering::Equal {
                    return ord;
                }
            }
            (Some(&ac), Some(&bc)) => {
                ai.next();
                bi.next();
                let ord = ac.to_lowercase().cmp(bc.to_lowercase());
                if ord != Ordering::Equal {
                    return ord;
                }
            }
        }
    }
}

/// Scans direct child `.pdf` files of `dir` without opening file descriptors.
pub fn scan_pdf_folder(dir: &Path) -> io::Result<Vec<DiscoveredPdf>> {
    scan_folder(dir, &["pdf"])
}

/// Scans direct children of `dir` with one of the lowercase extensions, in natural name order.
/// Office lock files (`~$name.xlsx`) are not documents.
pub fn scan_folder(dir: &Path, extensions: &[&str]) -> io::Result<Vec<DiscoveredPdf>> {
    let canonical_dir = dir.canonicalize()?;
    let meta = fs::metadata(&canonical_dir)?;
    if !meta.is_dir() {
        return Err(io::Error::new(
            io::ErrorKind::InvalidInput,
            "Đường dẫn được chọn không phải là thư mục.",
        ));
    }

    let mut entries = Vec::new();
    for item in fs::read_dir(&canonical_dir)? {
        let Ok(entry) = item else { continue };
        let path = entry.path();
        let Ok(file_meta) = fs::metadata(&path) else {
            continue;
        };
        if !file_meta.is_file() || !extensions.contains(&extension(&path).as_str()) {
            continue;
        }
        let Ok(canonical_file) = path.canonicalize() else {
            continue;
        };
        let name = canonical_file
            .file_name()
            .unwrap_or_default()
            .to_string_lossy()
            .into_owned();
        if name.is_empty() || name.starts_with("~$") {
            continue;
        }
        entries.push(DiscoveredPdf {
            path: canonical_file,
            name,
            size: file_meta.len(),
        });
    }

    entries.sort_by(|a, b| natural_cmp(&a.name, &b.name).then_with(|| a.name.cmp(&b.name)));
    Ok(entries)
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::fs::File;
    use std::io::Write;

    #[test]
    fn scans_only_top_level_pdfs_and_sorts_naturally() {
        let dir = tempfile::tempdir().unwrap();
        let nested = dir.path().join("sub");
        fs::create_dir(&nested).unwrap();
        File::create(nested.join("nested.pdf")).unwrap();
        File::create(dir.path().join("notes.txt")).unwrap();
        File::create(dir.path().join("book.xlsx")).unwrap();

        for (name, bytes) in [
            ("HS_10.pdf", b"%PDF-1.4 ten".as_slice()),
            ("HS_2.PDF", b"%PDF-1.4 two".as_slice()),
            ("HS_1.pdf", b"%PDF-1.4 one".as_slice()),
        ] {
            let mut f = File::create(dir.path().join(name)).unwrap();
            f.write_all(bytes).unwrap();
        }

        let found = scan_pdf_folder(dir.path()).unwrap();
        let names: Vec<&str> = found.iter().map(|e| e.name.as_str()).collect();
        assert_eq!(names, vec!["HS_1.pdf", "HS_2.PDF", "HS_10.pdf"]);
        assert_eq!(found[0].size, b"%PDF-1.4 one".len() as u64);
    }

    #[test]
    fn excel_scan_skips_office_lock_files_and_keeps_natural_order() {
        let dir = tempfile::tempdir().unwrap();
        for name in ["1-10.xlsx", "1-2.XLSX", "~$1-2.xlsx", "1-3.xls", "1-4.pdf"] {
            File::create(dir.path().join(name)).unwrap();
        }
        let found = scan_folder(dir.path(), &["xlsx", "xlsm", "xls"]).unwrap();
        let names: Vec<&str> = found.iter().map(|e| e.name.as_str()).collect();
        assert_eq!(names, vec!["1-2.XLSX", "1-3.xls", "1-10.xlsx"]);
    }

    #[test]
    fn empty_folder_returns_empty_list_and_file_path_errors() {
        let dir = tempfile::tempdir().unwrap();
        assert!(scan_pdf_folder(dir.path()).unwrap().is_empty());

        let file = dir.path().join("single.pdf");
        File::create(&file).unwrap();
        assert!(scan_pdf_folder(&file).is_err());
    }
}
