use serde::{Deserialize, Serialize};
use std::{
    fs::{self, File},
    io::{self, Write},
    path::{Path, PathBuf},
    sync::Mutex,
};
use tempfile::NamedTempFile;

#[derive(Clone, Copy, PartialEq, Eq)]
pub enum DocumentKind {
    Excel,
    Pdf,
}

#[derive(Default, Deserialize, Serialize)]
#[serde(default)]
pub struct RecentFiles {
    pub excel: Option<PathBuf>,
    pub pdf: Option<PathBuf>,
    pub pdf_folder: Option<PathBuf>,
}

// Paths stay in native app data. The frontend can only remember an issued file ID.
pub struct RecentStore {
    path: PathBuf,
    lock: Mutex<()>,
}
impl RecentStore {
    pub fn new(path: PathBuf) -> Self {
        Self {
            path,
            lock: Mutex::new(()),
        }
    }
    fn read_unlocked(&self) -> io::Result<RecentFiles> {
        match File::open(&self.path) {
            Ok(file) => serde_json::from_reader(file)
                .map_err(|e| io::Error::new(io::ErrorKind::InvalidData, e)),
            Err(e) if e.kind() == io::ErrorKind::NotFound => Ok(RecentFiles::default()),
            Err(e) => Err(e),
        }
    }
    pub fn read(&self) -> io::Result<RecentFiles> {
        let _guard = self
            .lock
            .lock()
            .map_err(|_| io::Error::other("Danh sách tệp đang bận."))?;
        self.read_unlocked()
    }
    fn update(&self, mutate: impl FnOnce(&mut RecentFiles)) -> io::Result<()> {
        let _guard = self
            .lock
            .lock()
            .map_err(|_| io::Error::other("Danh sách tệp đang bận."))?;
        let mut recent = match self.read_unlocked() {
            Ok(recent) => recent,
            // A successful new selection can repair a malformed settings file.
            Err(e) if e.kind() == io::ErrorKind::InvalidData => RecentFiles::default(),
            Err(e) => return Err(e),
        };
        mutate(&mut recent);
        let parent = self
            .path
            .parent()
            .ok_or_else(|| io::Error::other("Thư mục cài đặt không hợp lệ."))?;
        fs::create_dir_all(parent)?;
        let mut staged = NamedTempFile::new_in(parent)?;
        serde_json::to_writer(&mut staged, &recent)?;
        staged.flush()?;
        staged.as_file().sync_all()?;
        staged.persist(&self.path).map_err(|e| e.error)?;
        Ok(())
    }
    pub fn remember(&self, kind: DocumentKind, path: &Path) -> io::Result<()> {
        self.update(|recent| match kind {
            DocumentKind::Excel => recent.excel = Some(path.to_owned()),
            DocumentKind::Pdf => recent.pdf = Some(path.to_owned()),
        })
    }
    pub fn remember_pdf_folder(&self, path: &Path) -> io::Result<()> {
        self.update(|recent| {
            recent.pdf_folder = Some(path.to_owned());
        })
    }
    pub fn forget(&self, kind: DocumentKind) -> io::Result<()> {
        self.update(|recent| match kind {
            DocumentKind::Excel => recent.excel = None,
            DocumentKind::Pdf => recent.pdf = None,
        })
    }
    pub fn forget_pdf_folder(&self) -> io::Result<()> {
        self.update(|recent| {
            recent.pdf_folder = None;
        })
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::sync::Arc;

    #[test]
    fn first_launch_has_no_remembered_files() {
        let dir = tempfile::tempdir().unwrap();
        let recent = RecentStore::new(dir.path().join("recent.json"))
            .read()
            .unwrap();
        assert!(recent.excel.is_none() && recent.pdf.is_none());
    }
    #[test]
    fn pair_persists_and_replacing_one_keeps_the_other() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("settings/recent.json");
        let store = RecentStore::new(path.clone());
        let excel = dir.path().join("Mục lục.xlsx");
        let pdf = dir.path().join("Hồ sơ.pdf");
        let replacement = dir.path().join("Mục lục mới.xlsm");
        store.remember(DocumentKind::Excel, &excel).unwrap();
        store.remember(DocumentKind::Pdf, &pdf).unwrap();
        store.remember(DocumentKind::Excel, &replacement).unwrap();
        let reopened = RecentStore::new(path).read().unwrap();
        assert_eq!(reopened.excel, Some(replacement));
        assert_eq!(reopened.pdf, Some(pdf));
    }
    #[test]
    fn simultaneous_updates_keep_both_paths() {
        let dir = tempfile::tempdir().unwrap();
        let store = Arc::new(RecentStore::new(dir.path().join("recent.json")));
        std::thread::scope(|scope| {
            for (kind, name) in [
                (DocumentKind::Excel, "a.xlsx"),
                (DocumentKind::Pdf, "b.pdf"),
            ] {
                let store = store.clone();
                scope.spawn(move || store.remember(kind, Path::new(name)).unwrap());
            }
        });
        let recent = store.read().unwrap();
        assert_eq!(recent.excel, Some(PathBuf::from("a.xlsx")));
        assert_eq!(recent.pdf, Some(PathBuf::from("b.pdf")));
    }
    #[test]
    fn corrupt_settings_report_error_and_new_selection_repairs_them() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("recent.json");
        fs::write(&path, "invalid JSON").unwrap();
        let store = RecentStore::new(path);
        assert_eq!(
            store.read().err().unwrap().kind(),
            io::ErrorKind::InvalidData
        );
        store
            .remember(DocumentKind::Pdf, Path::new("new.pdf"))
            .unwrap();
        assert_eq!(store.read().unwrap().pdf, Some(PathBuf::from("new.pdf")));
    }
    #[test]
    fn storage_failure_is_reported() {
        let dir = tempfile::tempdir().unwrap();
        let parent = dir.path().join("not-a-directory");
        fs::write(&parent, "keep").unwrap();
        let store = RecentStore::new(parent.join("recent.json"));
        assert!(store
            .remember(DocumentKind::Excel, Path::new("a.xlsx"))
            .is_err());
        assert_eq!(fs::read_to_string(parent).unwrap(), "keep");
    }
    #[test]
    fn pdf_folder_persists_independently_and_legacy_json_still_loads() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("recent.json");
        fs::write(&path, r#"{"excel":"a.xlsx","pdf":"b.pdf"}"#).unwrap();
        let store = RecentStore::new(path.clone());
        let legacy = store.read().unwrap();
        assert_eq!(legacy.excel, Some(PathBuf::from("a.xlsx")));
        assert_eq!(legacy.pdf, Some(PathBuf::from("b.pdf")));
        assert!(legacy.pdf_folder.is_none());

        let folder = dir.path().join("HoSoPDF");
        store.remember_pdf_folder(&folder).unwrap();
        store
            .remember(DocumentKind::Pdf, Path::new("c.pdf"))
            .unwrap();
        let updated = RecentStore::new(path).read().unwrap();
        assert_eq!(updated.excel, Some(PathBuf::from("a.xlsx")));
        assert_eq!(updated.pdf, Some(PathBuf::from("c.pdf")));
        assert_eq!(updated.pdf_folder, Some(folder));
    }
    #[test]
    fn forget_clears_only_the_requested_entry() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("recent.json");
        let store = RecentStore::new(path.clone());
        let excel = dir.path().join("a.xlsx");
        let pdf = dir.path().join("b.pdf");
        let folder = dir.path().join("HoSoPDF");
        store.remember(DocumentKind::Excel, &excel).unwrap();
        store.remember(DocumentKind::Pdf, &pdf).unwrap();
        store.remember_pdf_folder(&folder).unwrap();

        store.forget(DocumentKind::Excel).unwrap();
        let after_excel = RecentStore::new(path.clone()).read().unwrap();
        assert!(after_excel.excel.is_none());
        assert_eq!(after_excel.pdf, Some(pdf));
        assert_eq!(after_excel.pdf_folder, Some(folder.clone()));

        store.forget(DocumentKind::Pdf).unwrap();
        let after_pdf = RecentStore::new(path.clone()).read().unwrap();
        assert!(after_pdf.excel.is_none());
        assert!(after_pdf.pdf.is_none());
        assert_eq!(after_pdf.pdf_folder, Some(folder));

        store.forget_pdf_folder().unwrap();
        let after_folder = RecentStore::new(path).read().unwrap();
        assert!(after_folder.excel.is_none());
        assert!(after_folder.pdf.is_none());
        assert!(after_folder.pdf_folder.is_none());
    }
}
