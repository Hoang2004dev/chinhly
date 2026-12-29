use crate::google_auth::{AuthStatus, GoogleAuthManager};
use crate::google_sheets::{
    CatalogFormatItem, CatalogTab, ExcelUpload, ExcelUploadResult, GoogleSheetsApi, HighlightBatch, HighlightSheet, IssueReport, IssueReportResult,
    SerialBatch, SerialSheet, SheetActionResult,
};
use crate::gsheet_catalog::{CatalogFormatOptions, CatalogFormatReport};
use crate::gsheet_grid::GridOperation;
use crate::gsheet_model::{BatchTabColorResult, CellUpdate, GSheetData, GSheetInfo, PollCell, PrintTabInfo, TabColorExpectation, TabColorResult, TabNameInfo};
use crate::local_excel_pdf::{export_workbook_sheets_pdf, pack_pdf_parts, LocalExportControl};
use crate::pdf_folder::{natural_cmp, scan_folder, scan_pdf_folder};
use crate::pdf_progress::{PdfProgress, PdfProgressStore};
use crate::recent_files::{DocumentKind as Kind, RecentStore};
use crate::workbook_io::{self, digest, extension, MAX_BOOK};
use base64::Engine as _;
use rfd::AsyncFileDialog;
use serde::Serialize;
use sha2::{Digest, Sha256};
use std::{
    collections::HashMap,
    fs::File,
    io::{Read, Seek, SeekFrom},
    path::{Path, PathBuf},
    sync::{Arc, Mutex},
    time::SystemTime,
};
use tauri::{
    ipc::{InvokeBody, Request, Response},
    Emitter, Manager, State, WebviewWindow,
};
use uuid::Uuid;

type Res<T> = Result<T, String>;
type Sessions<'a> = State<'a, Registry>;
type FolderSessions<'a> = State<'a, PdfFolderRegistry>;
const MAX_RANGE: u64 = 8 * 1024 * 1024;

struct Pdf {
    file: File,
    modified: Option<SystemTime>,
}
enum Source {
    Excel(Mutex<Option<[u8; 32]>>),
    Pdf(Mutex<Pdf>),
}
struct Document {
    path: PathBuf,
    size: u64,
    source: Source,
}
#[derive(Default)]
struct Registry(Mutex<HashMap<String, Arc<Document>>>);
#[derive(Default)]
struct PdfFolderState {
    folder: Option<PathBuf>,
    entries: HashMap<String, PathBuf>,
}
#[derive(Default)]
struct PdfFolderRegistry(Mutex<PdfFolderState>);
/// Các tệp Excel đang chờ đẩy lên Google Sheet. Giao diện chỉ biết mã, không biết đường dẫn.
#[derive(Default)]
struct ExcelBatchRegistry(Mutex<HashMap<String, PathBuf>>);
#[derive(Serialize)]
struct ExcelBatchEntry {
    id: String,
    name: String,
    size: u64,
}
#[derive(Serialize)]
struct Selected {
    id: String,
    name: String,
    size: u64,
    serial_key: String,
}
#[derive(Serialize)]
struct PdfFolderEntry {
    id: String,
    name: String,
    size: u64,
    progress: Option<PdfProgress>,
}
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct PdfFolder {
    name: String,
    entries: Vec<PdfFolderEntry>,
    active_entry_id: Option<String>,
}
#[derive(Serialize)]
struct Saved {
    name: String,
    backup: Option<String>,
}
#[derive(Default, Serialize)]
#[serde(rename_all = "camelCase")]
struct Restored {
    excel: Option<Selected>,
    pdf: Option<Selected>,
    pdf_folder: Option<PdfFolder>,
    warnings: Vec<String>,
}

fn label(path: &Path) -> String {
    path.file_name()
        .unwrap_or_default()
        .to_string_lossy()
        .into_owned()
}
fn folder_label(path: &Path) -> String {
    let name = label(path);
    if !name.is_empty() {
        return name;
    }
    path.to_string_lossy()
        .trim_start_matches(r"\\?\")
        .to_owned()
}
async fn blocking<T: Send + 'static>(job: impl FnOnce() -> Res<T> + Send + 'static) -> Res<T> {
    tauri::async_runtime::spawn_blocking(job)
        .await
        .map_err(|e| format!("Lỗi tác vụ đọc/ghi: {e}"))?
}
fn lock_err<T>(_: T) -> String {
    "Phiên tài liệu bị gián đoạn. Hãy mở lại file.".into()
}
impl Registry {
    fn get(&self, id: &str) -> Res<Arc<Document>> {
        self.0
            .lock()
            .map_err(lock_err)?
            .get(id)
            .cloned()
            .ok_or_else(|| "Tài liệu đã đóng hoặc mã mở không hợp lệ.".into())
    }
    fn add(&self, document: Document) -> Res<Selected> {
        let mut sessions = self.0.lock().map_err(lock_err)?;
        let id = Uuid::new_v4().to_string();
        let selected = Selected {
            name: label(&document.path),
            size: document.size,
            id: id.clone(),
            serial_key: format!("{:x}", Sha256::digest(document.path.as_os_str().as_encoded_bytes())),
        };
        sessions.insert(id, Arc::new(document));
        Ok(selected)
    }
}
enum OpenError {
    NotFound,
    Other(String),
}
impl OpenError {
    fn into_message(self) -> String {
        match self {
            Self::NotFound => "Tệp không còn tồn tại hoặc đã bị di chuyển/xóa.".into(),
            Self::Other(msg) => msg,
        }
    }
}
fn open_doc(path: PathBuf, kind: Kind) -> Result<Document, OpenError> {
    let path = path.canonicalize().map_err(|e| {
        if e.kind() == std::io::ErrorKind::NotFound {
            OpenError::NotFound
        } else {
            OpenError::Other(format!("Mở file: {e}"))
        }
    })?;
    let file = File::open(&path).map_err(|e| {
        if e.kind() == std::io::ErrorKind::NotFound {
            OpenError::NotFound
        } else {
            OpenError::Other(format!("Mở {}: {e}", label(&path)))
        }
    })?;
    let meta = file.metadata().map_err(|e| OpenError::Other(e.to_string()))?;
    if !meta.is_file() {
        return Err(OpenError::Other("Hãy chọn một tệp thông thường.".into()));
    }
    let size = meta.len();
    let source = match kind {
        Kind::Excel if matches!(extension(&path).as_str(), "xlsx" | "xlsm") => {
            if size > MAX_BOOK {
                return Err(OpenError::Other("Workbook vượt giới hạn mở 256 MiB.".into()));
            }
            Source::Excel(Mutex::new(None))
        }
        Kind::Pdf if extension(&path) == "pdf" => Source::Pdf(Mutex::new(Pdf {
            file,
            modified: meta.modified().ok(),
        })),
        _ => {
            return Err(OpenError::Other(
                "Phần mở rộng không phù hợp với khung đã chọn.".into(),
            ))
        }
    };
    Ok(Document { path, size, source })
}
fn open(path: PathBuf, kind: Kind) -> Res<Document> {
    open_doc(path, kind).map_err(OpenError::into_message)
}
async fn select(
    window: WebviewWindow,
    sessions: Sessions<'_>,
    kind: Kind,
) -> Res<Option<Selected>> {
    let dialog = AsyncFileDialog::new().set_parent(&window);
    let picked = match kind {
        Kind::Excel => {
            dialog
                .set_title("Mở bảng Excel")
                .add_filter("Excel", &["xlsx", "xlsm"])
                .pick_file()
                .await
        }
        Kind::Pdf => {
            dialog
                .set_title("Mở PDF đối chiếu")
                .add_filter("PDF", &["pdf"])
                .pick_file()
                .await
        }
    };
    let Some(picked) = picked else {
        return Ok(None);
    };
    let path = picked.path().to_path_buf();
    sessions
        .add(blocking(move || open(path, kind)).await?)
        .map(Some)
}
#[tauri::command]
async fn select_excel(window: WebviewWindow, sessions: Sessions<'_>) -> Res<Option<Selected>> {
    select(window, sessions, Kind::Excel).await
}
#[tauri::command]
async fn select_pdf(window: WebviewWindow, sessions: Sessions<'_>) -> Res<Option<Selected>> {
    select(window, sessions, Kind::Pdf).await
}
#[tauri::command]
async fn reopen_document(id: String, sessions: Sessions<'_>) -> Res<Selected> {
    let current = sessions.get(&id)?;
    let kind = match &current.source {
        Source::Excel(_) => Kind::Excel,
        Source::Pdf(_) => Kind::Pdf,
    };
    let path = current.path.clone();
    sessions.add(blocking(move || open(path, kind)).await?)
}
#[tauri::command]
async fn remember_document(
    id: String,
    sessions: Sessions<'_>,
    recent: State<'_, Arc<RecentStore>>,
) -> Res<()> {
    let doc = sessions.get(&id)?;
    let store = recent.inner().clone();
    blocking(move || {
        let kind = match &doc.source {
            Source::Excel(_) => Kind::Excel,
            Source::Pdf(_) => Kind::Pdf,
        };
        store
            .remember(kind, &doc.path)
            .map_err(|e| format!("Không nhớ được tệp cho lần mở sau: {e}"))
    })
    .await
}
#[tauri::command]
async fn forget_document(kind: String, recent: State<'_, Arc<RecentStore>>) -> Res<()> {
    let kind = match kind.as_str() {
        "excel" => Kind::Excel,
        "pdf" => Kind::Pdf,
        _ => return Err("Loại tệp không hợp lệ.".into()),
    };
    let store = recent.inner().clone();
    blocking(move || {
        store
            .forget(kind)
            .map_err(|e| format!("Không xóa được tệp đã nhớ: {e}"))
    })
    .await
}
async fn load_pdf_folder(
    dir: PathBuf,
    active_pdf_path: Option<PathBuf>,
    folder_reg: &PdfFolderRegistry,
    progress_store: &Arc<PdfProgressStore>,
) -> Res<(PathBuf, PdfFolder)> {
    let store = progress_store.clone();
    let (canonical_dir, discovered, progress_map) = blocking(move || {
        let canonical = dir.canonicalize().map_err(|e| {
            if e.kind() == std::io::ErrorKind::NotFound {
                "Thư mục PDF không còn tồn tại hoặc đã bị di chuyển/xóa.".to_string()
            } else {
                format!("Mở thư mục PDF: {e}")
            }
        })?;
        let entries = scan_pdf_folder(&canonical).map_err(|e| format!("Đọc thư mục PDF: {e}"))?;
        let progress_map = store.folder_progress(&canonical).unwrap_or_default();
        Ok((canonical, entries, progress_map))
    })
    .await?;

    let mut map = HashMap::with_capacity(discovered.len());
    let mut entries = Vec::with_capacity(discovered.len());
    let mut active_entry_id = None;
    for item in discovered {
        let id = Uuid::new_v4().to_string();
        if active_entry_id.is_none()
            && active_pdf_path
                .as_ref()
                .is_some_and(|active| *active == item.path)
        {
            active_entry_id = Some(id.clone());
        }
        let progress = progress_map.get(&item.name).cloned();
        map.insert(id.clone(), item.path);
        entries.push(PdfFolderEntry {
            id,
            name: item.name,
            size: item.size,
            progress,
        });
    }

    {
        let mut state = folder_reg.0.lock().map_err(lock_err)?;
        state.folder = Some(canonical_dir.clone());
        state.entries = map;
    }

    let folder = PdfFolder {
        name: folder_label(&canonical_dir),
        entries,
        active_entry_id,
    };
    Ok((canonical_dir, folder))
}
fn active_pdf_path(active_pdf_id: Option<String>, sessions: &Registry) -> Option<PathBuf> {
    let id = active_pdf_id?;
    let doc = sessions.get(&id).ok()?;
    matches!(doc.source, Source::Pdf(_)).then(|| doc.path.clone())
}
#[tauri::command]
async fn select_pdf_folder(
    window: WebviewWindow,
    active_pdf_id: Option<String>,
    sessions: Sessions<'_>,
    folder_reg: FolderSessions<'_>,
    recent: State<'_, Arc<RecentStore>>,
    progress_store: State<'_, Arc<PdfProgressStore>>,
) -> Res<Option<PdfFolder>> {
    let picked = AsyncFileDialog::new()
        .set_parent(&window)
        .set_title("Chọn thư mục chứa PDF")
        .pick_folder()
        .await;
    let Some(picked) = picked else {
        return Ok(None);
    };
    let active_path = active_pdf_path(active_pdf_id, &sessions);
    let (canonical_dir, folder) = load_pdf_folder(
        picked.path().to_path_buf(),
        active_path,
        &folder_reg,
        progress_store.inner(),
    )
    .await?;
    let store = recent.inner().clone();
    let _ = blocking(move || {
        store
            .remember_pdf_folder(&canonical_dir)
            .map_err(|e| e.to_string())
    })
    .await;
    Ok(Some(folder))
}
#[tauri::command]
async fn refresh_pdf_folder(
    active_pdf_id: Option<String>,
    sessions: Sessions<'_>,
    folder_reg: FolderSessions<'_>,
    progress_store: State<'_, Arc<PdfProgressStore>>,
) -> Res<Option<PdfFolder>> {
    let current_dir = folder_reg.0.lock().map_err(lock_err)?.folder.clone();
    let Some(dir) = current_dir else {
        return Ok(None);
    };
    let active_path = active_pdf_path(active_pdf_id, &sessions);
    let (_, folder) = load_pdf_folder(dir, active_path, &folder_reg, progress_store.inner()).await?;
    Ok(Some(folder))
}
#[tauri::command]
async fn save_pdf_progress(
    entry_id: String,
    last_page: Option<u32>,
    total_pages: Option<u32>,
    done: Option<bool>,
    folder_reg: FolderSessions<'_>,
    progress_store: State<'_, Arc<PdfProgressStore>>,
) -> Res<PdfProgress> {
    let (folder, path) = {
        let guard = folder_reg.0.lock().map_err(lock_err)?;
        let folder = guard
            .folder
            .clone()
            .ok_or_else(|| "Chưa mở thư mục PDF.".to_string())?;
        let path = guard
            .entries
            .get(&entry_id)
            .cloned()
            .ok_or_else(|| "Tệp PDF không còn trong danh sách thư mục.".to_string())?;
        (folder, path)
    };
    let file_name = label(&path);
    if file_name.is_empty() {
        return Err("Tên tệp PDF không hợp lệ.".into());
    }
    let store = progress_store.inner().clone();
    blocking(move || {
        store
            .save(&folder, &file_name, last_page, total_pages, done)
            .map_err(|e| format!("Không lưu được tiến độ PDF: {e}"))
    })
    .await
}
#[tauri::command]
async fn open_pdf_entry(
    entry_id: String,
    folder_reg: FolderSessions<'_>,
    sessions: Sessions<'_>,
) -> Res<Selected> {
    let path = folder_reg
        .0
        .lock()
        .map_err(lock_err)?
        .entries
        .get(&entry_id)
        .cloned()
        .ok_or_else(|| {
            "Tệp PDF không còn trong danh sách thư mục. Hãy làm mới thư mục.".to_string()
        })?;
    sessions.add(blocking(move || open(path, Kind::Pdf)).await?)
}
#[tauri::command]
async fn restore_documents(
    sessions: Sessions<'_>,
    folder_reg: FolderSessions<'_>,
    recent: State<'_, Arc<RecentStore>>,
    progress_store: State<'_, Arc<PdfProgressStore>>,
) -> Res<Restored> {
    let store = recent.inner().clone();
    let saved = blocking(move || {
        store
            .read()
            .map_err(|e| format!("Không đọc được danh sách tệp lần trước: {e}"))
    })
    .await?;
    let mut result = Restored::default();
    let mut restored_pdf_path = None;
    for (kind, path) in [(Kind::Excel, saved.excel), (Kind::Pdf, saved.pdf)] {
        let Some(path) = path else { continue };
        let name = label(&path);
        match blocking(move || Ok(open_doc(path, kind))).await? {
            Ok(doc) => {
                if kind == Kind::Pdf {
                    restored_pdf_path = Some(doc.path.clone());
                }
                match sessions.add(doc) {
                    Ok(file) => match kind {
                        Kind::Excel => result.excel = Some(file),
                        Kind::Pdf => result.pdf = Some(file),
                    },
                    Err(e) => result
                        .warnings
                        .push(format!("Không mở lại được {name}: {e}")),
                }
            }
            Err(OpenError::NotFound) => {
                let store = recent.inner().clone();
                let _ = blocking(move || store.forget(kind).map_err(|e| e.to_string())).await;
            }
            Err(OpenError::Other(e)) => result
                .warnings
                .push(format!("Không mở lại được {name}: {e}")),
        }
    }
    if let Some(folder_path) = saved.pdf_folder {
        let name = folder_label(&folder_path);
        let check_path = folder_path.clone();
        let is_missing = blocking(move || {
            Ok(matches!(
                std::fs::metadata(&check_path),
                Err(e) if e.kind() == std::io::ErrorKind::NotFound
            ))
        })
        .await?;
        if is_missing {
            let store = recent.inner().clone();
            let _ = blocking(move || store.forget_pdf_folder().map_err(|e| e.to_string())).await;
        } else {
            match load_pdf_folder(
                folder_path,
                restored_pdf_path,
                &folder_reg,
                progress_store.inner(),
            )
            .await
            {
                Ok((_, folder)) => result.pdf_folder = Some(folder),
                Err(e) => result
                    .warnings
                    .push(format!("Không mở lại được thư mục PDF {name}: {e}")),
            }
        }
    }
    Ok(result)
}
#[tauri::command]
fn close_document(id: String, sessions: Sessions<'_>) -> Res<()> {
    sessions.0.lock().map_err(lock_err)?.remove(&id);
    Ok(())
}
#[tauri::command]
async fn read_excel(id: String, sessions: Sessions<'_>) -> Res<Response> {
    let doc = sessions.get(&id)?;
    blocking(move || {
        let Source::Excel(ref baseline) = doc.source else {
            return Err("Tài liệu không phải Excel.".into());
        };
        let mut baseline = baseline.lock().map_err(lock_err)?;
        let mut bytes = Vec::with_capacity(doc.size as usize);
        File::open(&doc.path)
            .and_then(|f| f.take(MAX_BOOK + 1).read_to_end(&mut bytes))
            .map_err(|e| e.to_string())?;
        if bytes.len() as u64 > MAX_BOOK {
            return Err("Workbook vượt giới hạn mở 256 MiB.".into());
        }
        let fingerprint = digest(&bytes);
        if baseline.is_some_and(|previous| previous != fingerprint) {
            return Err(
                "Workbook đã được sửa bên ngoài. Dùng Tải lại Excel để mở phiên mới.".into(),
            );
        }
        *baseline = Some(fingerprint);
        Ok(Response::new(bytes))
    })
    .await
}
/// Chọn nhiều tệp, hoặc mọi tệp Excel nằm trực tiếp trong một thư mục.
#[tauri::command]
async fn select_excel_batch(
    folder: bool,
    window: WebviewWindow,
    batch: State<'_, ExcelBatchRegistry>,
) -> Res<Option<Vec<ExcelBatchEntry>>> {
    let dialog = AsyncFileDialog::new().set_parent(&window);
    let picked: Option<Vec<PathBuf>> = if folder {
        dialog
            .set_title("Chọn thư mục chứa file Excel")
            .pick_folder()
            .await
            .map(|dir| vec![dir.path().to_path_buf()])
    } else {
        dialog
            .set_title("Chọn các file Excel cần đẩy")
            .add_filter("Excel", &["xlsx", "xlsm"])
            .pick_files()
            .await
            .map(|files| files.iter().map(|f| f.path().to_path_buf()).collect())
    };
    let Some(paths) = picked else {
        return Ok(None);
    };
    let found = blocking(move || {
        if folder {
            // Định dạng cũ vẫn được liệt kê để giao diện báo lý do không đẩy được.
            return scan_folder(&paths[0], &["xlsx", "xlsm", "xls", "xlsb"])
                .map(|files| files.into_iter().map(|f| (f.path, f.name, f.size)).collect::<Vec<_>>())
                .map_err(|e| format!("Đọc thư mục Excel: {e}"));
        }
        let mut files = Vec::with_capacity(paths.len());
        for path in paths {
            let size = std::fs::metadata(&path)
                .map_err(|e| format!("Mở {}: {e}", label(&path)))?
                .len();
            let name = label(&path);
            files.push((path, name, size));
        }
        files.sort_by(|a, b| natural_cmp(&a.1, &b.1).then_with(|| a.1.cmp(&b.1)));
        Ok(files)
    })
    .await?;
    let mut paths = HashMap::with_capacity(found.len());
    let mut entries = Vec::with_capacity(found.len());
    for (path, name, size) in found {
        let id = Uuid::new_v4().to_string();
        paths.insert(id.clone(), path);
        entries.push(ExcelBatchEntry { id, name, size });
    }
    *batch.0.lock().map_err(lock_err)? = paths;
    Ok(Some(entries))
}
#[tauri::command]
async fn read_excel_batch_file(id: String, batch: State<'_, ExcelBatchRegistry>) -> Res<Response> {
    let path = batch
        .0
        .lock()
        .map_err(lock_err)?
        .get(&id)
        .cloned()
        .ok_or("File Excel không còn trong danh sách đã chọn.")?;
    blocking(move || {
        let mut bytes = Vec::new();
        File::open(&path)
            .and_then(|f| f.take(MAX_BOOK + 1).read_to_end(&mut bytes))
            .map_err(|e| format!("Đọc {}: {e}", label(&path)))?;
        if bytes.len() as u64 > MAX_BOOK {
            return Err("Workbook vượt giới hạn mở 256 MiB.".into());
        }
        Ok(Response::new(bytes))
    })
    .await
}
#[tauri::command]
async fn read_pdf_range(id: String, start: u64, end: u64, sessions: Sessions<'_>) -> Res<Response> {
    let doc = sessions.get(&id)?;
    if start > end || end > doc.size || end - start > MAX_RANGE {
        return Err("Khoảng đọc PDF không hợp lệ hoặc vượt 8 MiB.".into());
    }
    blocking(move || {
        let Source::Pdf(ref pdf) = doc.source else {
            return Err("Tài liệu không phải PDF.".into());
        };
        let mut pdf = pdf.lock().map_err(lock_err)?;
        let valid = |file: &Pdf| -> Res<()> {
            let m = file.file.metadata().map_err(|e| e.to_string())?;
            if m.len() != doc.size || m.modified().ok() != file.modified {
                return Err("PDF đã thay đổi trong lúc đọc. Hãy tải lại PDF.".into());
            }
            Ok(())
        };
        valid(&pdf)?;
        let mut bytes = vec![0; (end - start) as usize];
        pdf.file
            .seek(SeekFrom::Start(start))
            .and_then(|_| pdf.file.read_exact(&mut bytes))
            .map_err(|e| e.to_string())?;
        valid(&pdf)?;
        Ok(Response::new(bytes))
    })
    .await
}
#[tauri::command]
async fn save_excel(
    window: WebviewWindow,
    sessions: Sessions<'_>,
    request: Request<'_>,
) -> Res<Option<Saved>> {
    let headers = request.headers();
    let id = headers
        .get("x-document-id")
        .and_then(|v| v.to_str().ok())
        .ok_or("Thiếu mã workbook.")?;
    let copy = match headers.get("x-save-copy").and_then(|v| v.to_str().ok()) {
        Some("0") => false,
        Some("1") => true,
        _ => return Err("Thiếu chế độ lưu.".into()),
    };
    let doc = sessions.get(id)?;
    if !matches!(&doc.source, Source::Excel(_)) {
        return Err("Chỉ workbook có thể lưu.".into());
    }
    let InvokeBody::Raw(raw) = request.body() else {
        return Err("Thiếu dữ liệu Excel nhị phân.".into());
    };
    if raw.is_empty() || raw.len() as u64 > MAX_BOOK {
        return Err("Kích thước workbook không hợp lệ (tối đa 256 MiB).".into());
    }
    let requested = if copy {
        let ext = extension(&doc.path);
        let stem = doc.path.file_stem().unwrap_or_default().to_string_lossy();
        let chosen = AsyncFileDialog::new()
            .set_parent(&window)
            .set_title("Lưu bản sao Excel")
            .set_directory(doc.path.parent().ok_or("Thư mục workbook không hợp lệ.")?)
            .set_file_name(format!("{stem}_ban_sao.{ext}"))
            .add_filter("Excel", &[ext.as_str()])
            .save_file()
            .await;
        let Some(chosen) = chosen else {
            return Ok(None);
        };
        chosen.path().to_owned()
    } else {
        doc.path.clone()
    };
    let bytes = raw.to_vec();
    blocking(move || {
        let Source::Excel(ref baseline) = doc.source else {
            return Err("Tài liệu không phải Excel.".into());
        };
        let mut baseline = baseline.lock().map_err(lock_err)?;
        let expected = (*baseline).ok_or("Chưa đọc workbook trước khi lưu.")?;
        let (name, backup) = workbook_io::save(&doc.path, expected, &requested, copy, &bytes)?;
        if !copy {
            *baseline = Some(digest(&bytes));
        }
        Ok(Some(Saved {
            name,
            backup: backup.map(|p| p.to_string_lossy().into_owned()),
        }))
    })
    .await
}

#[tauri::command]
fn google_auth_status(auth: State<'_, Arc<GoogleAuthManager>>) -> Res<AuthStatus> {
    auth.status()
}

#[tauri::command]
async fn google_oauth_sign_in(
    auth: State<'_, Arc<GoogleAuthManager>>,
    api: State<'_, Arc<GoogleSheetsApi>>,
) -> Res<AuthStatus> {
    let status = auth.sign_in_oauth().await?;
    api.reset_drive_probe();
    Ok(status)
}

#[tauri::command]
fn google_oauth_cancel(auth: State<'_, Arc<GoogleAuthManager>>) {
    auth.cancel_oauth();
}

#[tauri::command]
fn google_oauth_sign_out(
    auth: State<'_, Arc<GoogleAuthManager>>,
    api: State<'_, Arc<GoogleSheetsApi>>,
) -> Res<AuthStatus> {
    let status = auth.sign_out_oauth()?;
    api.reset_drive_probe();
    Ok(status)
}

#[tauri::command]
fn google_save_service_account_config(
    raw_input: String,
    auth: State<'_, Arc<GoogleAuthManager>>,
    api: State<'_, Arc<GoogleSheetsApi>>,
) -> Res<AuthStatus> {
    let status = auth.save_config(&raw_input)?;
    api.reset_drive_probe();
    Ok(status)
}

#[tauri::command]
async fn gsheet_open(url: String, api: State<'_, Arc<GoogleSheetsApi>>) -> Res<GSheetInfo> {
    api.open(&url).await
}

#[tauri::command]
async fn gsheet_sort_tabs(
    spreadsheet_id: String,
    expected: Vec<CatalogTab>,
    ordered_ids: Vec<String>,
    api: State<'_, Arc<GoogleSheetsApi>>,
) -> Res<GSheetInfo> {
    api.sort_tabs(&spreadsheet_id, &expected, &ordered_ids).await
}

#[tauri::command]
async fn gsheet_read_serials(
    spreadsheet_id: String,
    tabs: Vec<CatalogTab>,
    api: State<'_, Arc<GoogleSheetsApi>>,
) -> Res<Vec<SerialSheet>> {
    api.read_serials(&spreadsheet_id, &tabs).await
}

#[tauri::command]
async fn gsheet_write_serials(
    spreadsheet_id: String,
    batches: Vec<SerialBatch>,
    restore: bool,
    api: State<'_, Arc<GoogleSheetsApi>>,
) -> Res<()> {
    api.write_serials(&spreadsheet_id, batches, restore).await
}

#[tauri::command]
async fn gsheet_read_highlights(
    spreadsheet_id: String,
    tabs: Vec<CatalogTab>,
    api: State<'_, Arc<GoogleSheetsApi>>,
) -> Res<Vec<HighlightSheet>> {
    api.read_highlights(&spreadsheet_id, &tabs).await
}

#[tauri::command]
async fn gsheet_write_highlights(
    spreadsheet_id: String,
    batches: Vec<HighlightBatch>,
    api: State<'_, Arc<GoogleSheetsApi>>,
) -> Res<()> {
    api.write_highlights(&spreadsheet_id, batches).await
}

#[tauri::command]
async fn gsheet_create_issue_report(
    spreadsheet_id: String,
    report: IssueReport,
    api: State<'_, Arc<GoogleSheetsApi>>,
) -> Res<IssueReportResult> {
    api.create_issue_report(&spreadsheet_id, &report).await
}

#[tauri::command]
async fn gsheet_read_sheet(
    spreadsheet_id: String,
    sheet_id: String,
    sheet_title: String,
    api: State<'_, Arc<GoogleSheetsApi>>,
) -> Res<GSheetData> {
    api.read_sheet(&spreadsheet_id, &sheet_id, &sheet_title)
        .await
}

#[tauri::command]
async fn gsheet_poll_sheet(
    spreadsheet_id: String,
    sheet_title: String,
    api: State<'_, Arc<GoogleSheetsApi>>,
) -> Res<HashMap<String, PollCell>> {
    api.poll_sheet(&spreadsheet_id, &sheet_title).await
}

#[tauri::command]
async fn gsheet_fast_poll(
    spreadsheet_id: String,
    sheet_id: String,
    sheet_title: String,
    api: State<'_, Arc<GoogleSheetsApi>>,
) -> Res<GSheetData> {
    api.fast_poll_sheet(&spreadsheet_id, &sheet_id, &sheet_title)
        .await
}

#[tauri::command]
async fn gsheet_check_revision(
    spreadsheet_id: String,
    api: State<'_, Arc<GoogleSheetsApi>>,
) -> Res<Option<String>> {
    api.check_revision(&spreadsheet_id).await
}

#[tauri::command]
async fn gsheet_sheet_action(
    spreadsheet_id: String,
    sheet_id: String,
    action: String,
    value: serde_json::Value,
    target_sheet_id: Option<String>,
    api: State<'_, Arc<GoogleSheetsApi>>,
) -> Res<SheetActionResult> {
    api.sheet_action(&spreadsheet_id, &sheet_id, &action, &value, target_sheet_id.as_deref()).await
}

#[tauri::command]
async fn gsheet_grid_update(
    spreadsheet_id: String,
    sheet_id: String,
    operations: Vec<GridOperation>,
    api: State<'_, Arc<GoogleSheetsApi>>,
) -> Res<()> {
    api.grid_update(&spreadsheet_id, &sheet_id, &operations).await
}

#[tauri::command]
async fn gsheet_format_catalog(
    spreadsheet_id: String,
    sheet_id: String,
    sheet_title: String,
    options: Option<CatalogFormatOptions>,
    apply: bool,
    api: State<'_, Arc<GoogleSheetsApi>>,
) -> Res<CatalogFormatReport> {
    api.format_catalog(&spreadsheet_id, &sheet_id, &sheet_title, options.unwrap_or_default(), apply)
        .await
}

#[tauri::command]
async fn gsheet_format_catalogs(
    spreadsheet_id: String,
    tabs: Vec<CatalogTab>,
    options: Option<CatalogFormatOptions>,
    apply: bool,
    api: State<'_, Arc<GoogleSheetsApi>>,
) -> Res<Vec<CatalogFormatItem>> {
    api.format_catalogs(&spreadsheet_id, &tabs, options.unwrap_or_default(), apply).await
}

#[tauri::command]
async fn gsheet_upload_excel(
    spreadsheet_id: String,
    upload: ExcelUpload,
    api: State<'_, Arc<GoogleSheetsApi>>,
) -> Res<ExcelUploadResult> {
    api.upload_excel(&spreadsheet_id, &upload).await
}

#[tauri::command]
async fn gsheet_tab_names(
    spreadsheet_id: String,
    api: State<'_, Arc<GoogleSheetsApi>>,
) -> Res<Vec<TabNameInfo>> {
    api.tab_names(&spreadsheet_id).await
}

#[tauri::command]
async fn gsheet_print_tabs(
    spreadsheet_id: String,
    api: State<'_, Arc<GoogleSheetsApi>>,
) -> Res<PrintTabs> {
    let (name, tabs) = api.print_tabs(&spreadsheet_id).await?;
    Ok(PrintTabs { name, tabs })
}

#[tauri::command]
async fn gsheet_export_pdf(
    spreadsheet_id: String,
    sheet_id: String,
    api: State<'_, Arc<GoogleSheetsApi>>,
) -> Res<Response> {
    Ok(Response::new(api.export_sheet_pdf(&spreadsheet_id, &sheet_id).await?))
}

#[tauri::command]
async fn gsheet_clear_tab_colors(
    spreadsheet_id: String,
    items: Vec<TabColorExpectation>,
    api: State<'_, Arc<GoogleSheetsApi>>,
) -> Res<TabColorResult> {
    api.clear_tab_colors(&spreadsheet_id, &items).await
}

#[tauri::command]
async fn gsheet_batch_tab_colors(
    spreadsheet_id: String,
    items: Vec<TabColorExpectation>,
    target_color: String,
    api: State<'_, Arc<GoogleSheetsApi>>,
) -> Res<BatchTabColorResult> {
    api.batch_tab_colors(&spreadsheet_id, &items, &target_color).await
}

const MAX_PDF: usize = 1 << 30;

fn safe_pdf_name(raw: &str) -> String {
    let cleaned: String = raw
        .chars()
        .map(|c| if c.is_control() || matches!(c, '<' | '>' | ':' | '"' | '/' | '\\' | '|' | '?' | '*') { '_' } else { c })
        .collect();
    let trimmed = cleaned.trim().trim_end_matches('.');
    let base = if trimmed.is_empty() { "IN_2_MAT" } else { trimmed };
    let base: String = base.chars().take(180).collect();
    if base.to_ascii_lowercase().ends_with(".pdf") { base } else { format!("{base}.pdf") }
}

/// Lưu PDF đã ghép ra vị trí người dùng chọn; trả về đường dẫn hoặc None nếu hủy.
#[tauri::command]
async fn save_pdf_file(window: WebviewWindow, request: Request<'_>) -> Res<Option<String>> {
    let encoded = request
        .headers()
        .get("x-file-name")
        .and_then(|v| v.to_str().ok())
        .unwrap_or("IN_2_MAT.pdf");
    let decoded = url::form_urlencoded::parse(format!("n={encoded}").as_bytes())
        .next()
        .map(|(_, v)| v.into_owned())
        .unwrap_or_default();
    let InvokeBody::Raw(raw) = request.body() else {
        return Err("Thiếu dữ liệu PDF.".into());
    };
    if raw.len() > MAX_PDF || !raw.starts_with(b"%PDF") {
        return Err("Dữ liệu PDF không hợp lệ.".into());
    }
    let chosen = AsyncFileDialog::new()
        .set_parent(&window)
        .set_title("Lưu PDF in hai mặt")
        .set_file_name(safe_pdf_name(&decoded))
        .add_filter("PDF", &["pdf"])
        .save_file()
        .await;
    let Some(chosen) = chosen else {
        return Ok(None);
    };
    let path = chosen.path().to_owned();
    let bytes = raw.to_vec();
    blocking(move || {
        std::fs::write(&path, &bytes).map_err(|e| format!("Không ghi được file PDF: {e}"))?;
        Ok(Some(path.to_string_lossy().into_owned()))
    })
    .await
}

#[derive(Clone, Serialize)]
#[serde(rename_all = "camelCase")]
struct LocalDuplexProgress {
    done: usize,
    total: usize,
    name: String,
}

/// Xuất danh sách sheet của tệp Excel cục bộ ra PDF (trả về buffer nhị phân gồm từng PDF theo đúng thứ tự).
#[tauri::command]
async fn export_local_excel_pdfs(
    window: WebviewWindow,
    request: Request<'_>,
    sessions: Sessions<'_>,
    control: State<'_, Arc<LocalExportControl>>,
) -> Res<Response> {
    let doc_id = request
        .headers()
        .get("x-document-id")
        .and_then(|v| v.to_str().ok())
        .map(str::trim)
        .filter(|s| !s.is_empty())
        .ok_or("Thiếu mã tệp Excel đang mở.")?
        .to_string();
    let encoded_names = request
        .headers()
        .get("x-sheet-names")
        .and_then(|v| v.to_str().ok())
        .ok_or("Thiếu danh sách sheet cần xuất PDF.")?;
    let names_bytes = base64::engine::general_purpose::STANDARD
        .decode(encoded_names)
        .map_err(|_| "Danh sách sheet không hợp lệ.".to_string())?;
    let sheet_names: Vec<String> =
        serde_json::from_slice(&names_bytes).map_err(|_| "Danh sách sheet không hợp lệ.".to_string())?;
    if sheet_names.is_empty() {
        return Err("Chưa chọn sheet nào để xuất PDF.".into());
    }
    let concurrency: usize = request
        .headers()
        .get("x-concurrency")
        .and_then(|v| v.to_str().ok())
        .and_then(|s| s.trim().parse::<usize>().ok())
        .unwrap_or(4)
        .clamp(1, 4);

    let doc = {
        let guard = sessions
            .0
            .lock()
            .map_err(|_| "Không thể truy cập phiên tài liệu.".to_string())?;
        guard
            .get(&doc_id)
            .cloned()
            .ok_or("Tệp Excel chưa được mở hoặc đã đóng.")?
    };
    let disk_path = match &doc.source {
        Source::Excel(_) => doc.path.clone(),
        Source::Pdf(_) => return Err("Tài liệu đang chọn không phải tệp Excel.".into()),
    };

    let override_bytes: Option<Vec<u8>> = match request.body() {
        InvokeBody::Raw(raw) if !raw.is_empty() => {
            if raw.len() as u64 > MAX_BOOK {
                return Err("Dữ liệu Excel vượt quá dung lượng cho phép.".into());
            }
            Some(raw.to_vec())
        }
        _ => None,
    };

    let ctrl = Arc::clone(&control);
    ctrl.reset();

    let packed = blocking(move || {
        let _override_dir;
        let source_path = if let Some(bytes) = override_bytes {
            let dir = tempfile::tempdir().map_err(|e| format!("Không tạo được thư mục tạm: {e}"))?;
            let ext = disk_path
                .extension()
                .and_then(|s| s.to_str())
                .filter(|s| s.eq_ignore_ascii_case("xlsx") || s.eq_ignore_ascii_case("xlsm"))
                .unwrap_or("xlsx");
            let temp_book = dir.path().join(format!("unsaved.{ext}"));
            std::fs::write(&temp_book, &bytes)
                .map_err(|e| format!("Không ghi được bản Excel tạm: {e}"))?;
            _override_dir = Some(dir);
            temp_book
        } else {
            _override_dir = None;
            disk_path
        };

        let parts = export_workbook_sheets_pdf(&source_path, &sheet_names, concurrency, &ctrl, |done, total, name| {
            let _ = window.emit(
                "local-duplex-progress",
                LocalDuplexProgress {
                    done,
                    total,
                    name: name.to_string(),
                },
            );
        })?;
        pack_pdf_parts(&parts)
    })
    .await?;

    Ok(Response::new(packed))
}

#[tauri::command]
fn cancel_local_excel_pdf(control: State<'_, Arc<LocalExportControl>>) {
    control.cancel();
}

#[derive(Serialize)]
struct PrintTabs {
    name: String,
    tabs: Vec<PrintTabInfo>,
}

#[tauri::command]
async fn gsheet_update_cells(
    spreadsheet_id: String,
    sheet_title: String,
    changes: Vec<CellUpdate>,
    api: State<'_, Arc<GoogleSheetsApi>>,
) -> Res<HashMap<String, PollCell>> {
    api.update_cells(&spreadsheet_id, &sheet_title, &changes)
        .await
}

pub fn run() {
    tauri::Builder::default()
        .manage(Registry::default())
        .manage(PdfFolderRegistry::default())
        .manage(ExcelBatchRegistry::default())
        .manage(Arc::new(LocalExportControl::default()))
        .setup(|app| {
            let data_dir = app.path().app_data_dir()?;
            let path = data_dir.join("recent-documents.json");
            app.manage(Arc::new(RecentStore::new(path)));
            app.manage(Arc::new(PdfProgressStore::new(
                data_dir.join("pdf-progress.json"),
            )));
            let config_dir = if cfg!(debug_assertions) {
                PathBuf::from(env!("CARGO_MANIFEST_DIR"))
                    .parent()
                    .expect("Thiếu thư mục gốc dự án")
                    .to_path_buf()
            } else {
                std::env::current_exe()?
                    .parent()
                    .ok_or_else(|| std::io::Error::other("Không xác định được thư mục ứng dụng"))?
                    .to_path_buf()
            };
            let auth = Arc::new(GoogleAuthManager::with_paths(
                config_dir.join("google-sheet.json"),
                data_dir.join("google-oauth-token.json"),
                config_dir.clone(),
            ));
            let sheets_api = Arc::new(GoogleSheetsApi::new(auth.clone()));
            app.manage(auth);
            app.manage(sheets_api);
            Ok(())
        })
        .invoke_handler(tauri::generate_handler![
            select_excel,
            select_pdf,
            select_pdf_folder,
            refresh_pdf_folder,
            open_pdf_entry,
            save_pdf_progress,
            reopen_document,
            remember_document,
            forget_document,
            restore_documents,
            read_excel,
            read_pdf_range,
            save_excel,
            close_document,
            google_auth_status,
            google_oauth_sign_in,
            google_oauth_cancel,
            google_oauth_sign_out,
            google_save_service_account_config,
            gsheet_open,
            gsheet_sort_tabs,
            gsheet_read_serials,
            gsheet_write_serials,
            gsheet_read_highlights,
            gsheet_write_highlights,
            gsheet_create_issue_report,
            gsheet_read_sheet,
            gsheet_poll_sheet,
            gsheet_fast_poll,
            gsheet_check_revision,
            gsheet_sheet_action,
            gsheet_grid_update,
            gsheet_update_cells,
            gsheet_format_catalog,
            gsheet_format_catalogs,
            gsheet_tab_names,
            gsheet_print_tabs,
            gsheet_upload_excel,
            select_excel_batch,
            read_excel_batch_file,
            gsheet_export_pdf,
            gsheet_clear_tab_colors,
            gsheet_batch_tab_colors,
            export_local_excel_pdfs,
            cancel_local_excel_pdf,
            save_pdf_file,
        ])
        .run(tauri::generate_context!())
        .expect("Không khởi động được Đối chiếu Excel · PDF");
}
