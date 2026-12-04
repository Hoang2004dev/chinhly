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
    pub fn remember(&self, kind: DocumentKind, path: &Path) -> io::Result<()> {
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
        match kind {
            DocumentKind::Excel => recent.excel = Some(path.to_owned()),
            DocumentKind::Pdf => recent.pdf = Some(path.to_owned()),
        }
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
}
