use serde::{Deserialize, Serialize};
use std::{
    collections::HashMap,
    fs::{self, File},
    io::{self, BufReader, BufWriter, Write},
    path::{Path, PathBuf},
    sync::Mutex,
    time::{SystemTime, UNIX_EPOCH},
};
use tempfile::NamedTempFile;

#[derive(Debug, Clone, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", default)]
pub struct PdfProgress {
    pub last_page: u32,
    pub total_pages: u32,
    pub done: bool,
    pub updated_at: u64,
}

type FolderMap = HashMap<String, HashMap<String, PdfProgress>>;

fn now_epoch_secs() -> u64 {
    SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .map(|d| d.as_secs())
        .unwrap_or(0)
}

fn folder_key(folder: &Path) -> String {
    folder.to_string_lossy().into_owned()
}

/// Persists per-file reading & review progress for PDF folders in AppData.
pub struct PdfProgressStore {
    path: PathBuf,
    lock: Mutex<()>,
}

impl PdfProgressStore {
    pub fn new(path: PathBuf) -> Self {
        Self {
            path,
            lock: Mutex::new(()),
        }
    }

    fn read_unlocked(&self) -> io::Result<FolderMap> {
        match File::open(&self.path) {
            Ok(file) => serde_json::from_reader(BufReader::new(file))
                .map_err(|e| io::Error::new(io::ErrorKind::InvalidData, e)),
            Err(e) if e.kind() == io::ErrorKind::NotFound => Ok(HashMap::new()),
            Err(e) => Err(e),
        }
    }

    pub fn folder_progress(&self, folder: &Path) -> io::Result<HashMap<String, PdfProgress>> {
        let _guard = self
            .lock
            .lock()
            .map_err(|_| io::Error::other("Dữ liệu tiến độ PDF đang bận."))?;
        let mut map = self.read_unlocked()?;
        Ok(map.remove(&folder_key(folder)).unwrap_or_default())
    }

    pub fn save(
        &self,
        folder: &Path,
        file_name: &str,
        last_page: Option<u32>,
        total_pages: Option<u32>,
        done: Option<bool>,
    ) -> io::Result<PdfProgress> {
        let _guard = self
            .lock
            .lock()
            .map_err(|_| io::Error::other("Dữ liệu tiến độ PDF đang bận."))?;
        let mut map = match self.read_unlocked() {
            Ok(map) => map,
            // Repair malformed progress storage on the next valid write.
            Err(e) if e.kind() == io::ErrorKind::InvalidData => HashMap::new(),
            Err(e) => return Err(e),
        };
        let key = folder_key(folder);
        let folder_entries = map.entry(key).or_default();
        let previous = folder_entries.get(file_name);
        let mut entry = previous.cloned().unwrap_or_default();
        if let Some(total) = total_pages {
            entry.total_pages = total;
        }
        if let Some(page) = last_page {
            entry.last_page = if entry.total_pages > 0 {
                page.clamp(1, entry.total_pages)
            } else {
                page.max(1)
            };
        } else if entry.total_pages > 0 && entry.last_page > entry.total_pages {
            entry.last_page = entry.total_pages;
        }
        if let Some(flag) = done {
            entry.done = flag;
        }
        // Switching files can flush a page that the delayed save already wrote.
        if previous == Some(&entry) {
            return Ok(entry);
        }
        entry.updated_at = now_epoch_secs();
        folder_entries.insert(file_name.to_owned(), entry.clone());

        let parent = self
            .path
            .parent()
            .ok_or_else(|| io::Error::other("Thư mục cài đặt không hợp lệ."))?;
        fs::create_dir_all(parent)?;
        let mut staged = NamedTempFile::new_in(parent)?;
        {
            let mut writer = BufWriter::new(&mut staged);
            serde_json::to_writer(&mut writer, &map)?;
            writer.flush()?;
        }
        staged.as_file().sync_all()?;
        staged.persist(&self.path).map_err(|e| e.error)?;
        Ok(entry)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn missing_file_returns_empty_and_preserves_fields_across_partial_updates() {
        let dir = tempfile::tempdir().unwrap();
        let folder = dir.path().join("HoSo");
        let store = PdfProgressStore::new(dir.path().join("settings/pdf-progress.json"));

        assert!(store.folder_progress(&folder).unwrap().is_empty());

        let first = store
            .save(&folder, "HS_01.pdf", Some(7), Some(20), None)
            .unwrap();
        assert_eq!(first.last_page, 7);
        assert_eq!(first.total_pages, 20);
        assert!(!first.done);

        // Marking done without page numbers keeps existing page & total_pages.
        let marked = store
            .save(&folder, "HS_01.pdf", None, None, Some(true))
            .unwrap();
        assert_eq!(marked.last_page, 7);
        assert_eq!(marked.total_pages, 20);
        assert!(marked.done);

        // Turning pages keeps done status and clamps out-of-range page numbers.
        let turned = store
            .save(&folder, "HS_01.pdf", Some(99), Some(20), None)
            .unwrap();
        assert_eq!(turned.last_page, 20);
        assert!(turned.done);
    }

    #[test]
    fn repeated_flush_preserves_timestamp_and_changed_page_keeps_all_entries() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("pdf-progress.json");
        let folder = dir.path().join("Hồ sơ");
        let store = PdfProgressStore::new(path.clone());
        let entry = PdfProgress {
            last_page: 3,
            total_pages: 10,
            done: true,
            updated_at: 42,
        };
        let files = (0..500)
            .map(|i| (format!("HS_{i}.pdf"), entry.clone()))
            .collect();
        let initial = FolderMap::from([(folder_key(&folder), files)]);
        let bytes = serde_json::to_vec_pretty(&initial).unwrap();
        fs::write(&path, &bytes).unwrap();

        let same = store
            .save(&folder, "HS_2.pdf", Some(3), Some(10), None)
            .unwrap();
        assert_eq!(same, entry);
        assert_eq!(fs::read(&path).unwrap(), bytes);

        store
            .save(&folder, "HS_2.pdf", Some(4), None, None)
            .unwrap();
        let saved = store.folder_progress(&folder).unwrap();
        assert_eq!(saved.len(), 500);
        assert_eq!(saved["HS_2.pdf"].last_page, 4);
        assert!(saved["HS_2.pdf"].done);
        assert_eq!(saved["HS_499.pdf"], entry);
    }

    #[test]
    fn isolates_folders_with_same_basename_and_repairs_corrupt_json() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("pdf-progress.json");
        let folder_a = dir.path().join("a/HoSo");
        let folder_b = dir.path().join("b/HoSo");
        let store = PdfProgressStore::new(path.clone());

        store
            .save(&folder_a, "1.pdf", Some(3), Some(10), Some(true))
            .unwrap();
        store
            .save(&folder_b, "1.pdf", Some(1), Some(5), Some(false))
            .unwrap();

        let map_a = store.folder_progress(&folder_a).unwrap();
        let map_b = store.folder_progress(&folder_b).unwrap();
        assert_eq!(map_a["1.pdf"].last_page, 3);
        assert!(map_a["1.pdf"].done);
        assert_eq!(map_b["1.pdf"].last_page, 1);
        assert!(!map_b["1.pdf"].done);

        fs::write(&path, "not valid json").unwrap();
        assert_eq!(
            store.folder_progress(&folder_a).err().unwrap().kind(),
            io::ErrorKind::InvalidData
        );
        store
            .save(&folder_a, "2.pdf", Some(4), Some(8), None)
            .unwrap();
        assert_eq!(
            store.folder_progress(&folder_a).unwrap()["2.pdf"].last_page,
            4
        );
    }
}
