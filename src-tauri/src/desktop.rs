use crate::document_pair::{find_document_pair, PairMatch};
use crate::google_auth::{AuthStatus, GoogleAuthManager};
use crate::google_sheets::{GoogleSheetsApi, SheetActionResult};
use crate::gsheet_grid::GridOperation;
use crate::gsheet_model::{CellUpdate, GSheetData, GSheetInfo, PollCell};
use crate::pdf_folder::{adjacent_pdf, scan_pdf_folder};
use crate::recent_files::{DocumentKind as Kind, RecentStore};
use crate::workbook_io::{self, digest, extension, MAX_BOOK};
use base64::{engine::general_purpose::STANDARD as BASE64_STANDARD, Engine as _};
use rfd::AsyncFileDialog;
use serde::Serialize;
use sha2::{Digest, Sha256};
use std::{
    collections::HashMap,
    fs::File,
    io::{Read, Seek, SeekFrom, Write},
    path::{Path, PathBuf},
    process::Command,
    sync::{Arc, Mutex},
    time::SystemTime,
};
use tauri::{
    ipc::{InvokeBody, Request, Response},
    Manager, State, WebviewWindow,
};
use uuid::Uuid;

type Res<T> = Result<T, String>;
type Sessions<'a> = State<'a, Registry>;
type FolderSessions<'a> = State<'a, PdfFolderRegistry>;
const MAX_RANGE: u64 = 8 * 1024 * 1024;
const EXCEL_EXTENSIONS: &[&str] = &["xlsx", "xlsm"];
const PDF_EXTENSIONS: &[&str] = &["pdf"];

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
impl Document {
    fn kind(&self) -> Kind {
        match &self.source {
            Source::Excel(_) => Kind::Excel,
            Source::Pdf(_) => Kind::Pdf,
        }
    }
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
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct Selected {
    id: String,
    name: String,
    size: u64,
    #[serde(skip_serializing_if = "Option::is_none")]
    workbook_key: Option<String>,
}
#[derive(Serialize)]
#[serde(tag = "status", rename_all = "camelCase")]
enum PairedDocument {
    Opened { file: Selected },
    Current,
    Missing,
    Ambiguous,
}
#[derive(Serialize)]
struct PdfFolderEntry {
    id: String,
    key: String,
    name: String,
    size: u64,
}
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct PdfFolder {
    key: String,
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
fn path_key(path: &Path) -> String {
    format!("{:x}", Sha256::digest(path.as_os_str().as_encoded_bytes()))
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
            workbook_key: matches!(document.source, Source::Excel(_))
                .then(|| path_key(&document.path)),
        };
        sessions.insert(id, Arc::new(document));
        Ok(selected)
    }
}
fn open(path: PathBuf, kind: Kind) -> Res<Document> {
    let path = path.canonicalize().map_err(|e| format!("Mở file: {e}"))?;
    let file = File::open(&path).map_err(|e| format!("Mở {}: {e}", label(&path)))?;
    let meta = file.metadata().map_err(|e| e.to_string())?;
    if !meta.is_file() {
        return Err("Hãy chọn một tệp thông thường.".into());
    }
    let size = meta.len();
    let ext = extension(&path);
    let source = match kind {
        Kind::Excel if EXCEL_EXTENSIONS.contains(&ext.as_str()) => {
            if size > MAX_BOOK {
                return Err("Workbook vượt giới hạn mở 256 MiB.".into());
            }
            Source::Excel(Mutex::new(None))
        }
        Kind::Pdf if PDF_EXTENSIONS.contains(&ext.as_str()) => Source::Pdf(Mutex::new(Pdf {
            file,
            modified: meta.modified().ok(),
        })),
        _ => return Err("Phần mở rộng không phù hợp với khung đã chọn.".into()),
    };
    Ok(Document { path, size, source })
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
                .add_filter("Excel", EXCEL_EXTENSIONS)
                .pick_file()
                .await
        }
        Kind::Pdf => {
            dialog
                .set_title("Mở PDF đối chiếu")
                .add_filter("PDF", PDF_EXTENSIONS)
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
    let kind = current.kind();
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
        store
            .remember(doc.kind(), &doc.path)
            .map_err(|e| format!("Không nhớ được tệp cho lần mở sau: {e}"))
    })
    .await
}
async fn load_pdf_folder(
    dir: PathBuf,
    active_pdf_path: Option<PathBuf>,
    folder_reg: &PdfFolderRegistry,
) -> Res<(PathBuf, PdfFolder)> {
    let (canonical_dir, discovered) = blocking(move || {
        let canonical = dir
            .canonicalize()
            .map_err(|e| format!("Mở thư mục PDF: {e}"))?;
        let entries = scan_pdf_folder(&canonical).map_err(|e| format!("Đọc thư mục PDF: {e}"))?;
        Ok((canonical, entries))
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
        let key = path_key(&item.path);
        map.insert(id.clone(), item.path);
        entries.push(PdfFolderEntry {
            id,
            key,
            name: item.name,
            size: item.size,
        });
    }

    {
        let mut state = folder_reg.0.lock().map_err(lock_err)?;
        state.folder = Some(canonical_dir.clone());
        state.entries = map;
    }

    let folder = PdfFolder {
        key: path_key(&canonical_dir),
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
    use_active_folder: Option<bool>,
    sessions: Sessions<'_>,
    folder_reg: FolderSessions<'_>,
    recent: State<'_, Arc<RecentStore>>,
) -> Res<Option<PdfFolder>> {
    let active_path = active_pdf_path(active_pdf_id, &sessions);
    let dir = if use_active_folder.unwrap_or(false) {
        active_path
            .as_deref()
            .and_then(Path::parent)
            .ok_or("Không tìm thấy thư mục của PDF đang mở.")?
            .to_path_buf()
    } else {
        let picked = AsyncFileDialog::new()
            .set_parent(&window)
            .set_title("Chọn thư mục chứa PDF")
            .pick_folder()
            .await;
        let Some(picked) = picked else {
            return Ok(None);
        };
        picked.path().to_path_buf()
    };
    let (canonical_dir, folder) = load_pdf_folder(dir, active_path, &folder_reg).await?;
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
) -> Res<Option<PdfFolder>> {
    let current_dir = folder_reg.0.lock().map_err(lock_err)?.folder.clone();
    let Some(dir) = current_dir else {
        return Ok(None);
    };
    let active_path = active_pdf_path(active_pdf_id, &sessions);
    let (_, folder) = load_pdf_folder(dir, active_path, &folder_reg).await?;
    Ok(Some(folder))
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
async fn step_pdf_file(id: String, forward: bool, sessions: Sessions<'_>) -> Res<Option<Selected>> {
    let path = active_pdf_path(Some(id), &sessions).ok_or("Chưa có tệp PDF để chuyển.")?;
    let next = blocking(move || {
        adjacent_pdf(&path, forward)
            .map_err(|e| format!("Không chuyển được tệp PDF: {e}"))?
            .map(|path| open(path, Kind::Pdf))
            .transpose()
    })
    .await?;
    next.map(|document| sessions.add(document)).transpose()
}
#[tauri::command]
async fn open_paired_document(
    id: String,
    current_id: Option<String>,
    sessions: Sessions<'_>,
    folder_reg: FolderSessions<'_>,
) -> Res<PairedDocument> {
    let source = sessions.get(&id)?;
    let (kind, extensions) = match source.kind() {
        Kind::Excel => (Kind::Pdf, PDF_EXTENSIONS),
        Kind::Pdf => (Kind::Excel, EXCEL_EXTENSIONS),
    };
    let current = current_id
        .and_then(|id| sessions.get(&id).ok())
        .filter(|doc| doc.kind() == kind);
    let current_dir = current
        .as_ref()
        .and_then(|doc| doc.path.parent())
        .map(Path::to_path_buf);
    let pdf_dir = if kind == Kind::Pdf {
        folder_reg.0.lock().map_err(lock_err)?.folder.clone()
    } else {
        None
    };
    let matched = blocking(move || {
        let folders = [current_dir.as_deref(), pdf_dir.as_deref()];
        find_document_pair(&source.path, folders.into_iter().flatten(), extensions)
            .map_err(|e| format!("Tìm tệp tương ứng: {e}"))
    })
    .await?;
    match matched {
        PairMatch::Missing => Ok(PairedDocument::Missing),
        PairMatch::Ambiguous => Ok(PairedDocument::Ambiguous),
        PairMatch::Found(path) if current.as_ref().is_some_and(|doc| doc.path == path) => {
            Ok(PairedDocument::Current)
        }
        PairMatch::Found(path) => {
            let file = sessions.add(blocking(move || open(path, kind)).await?)?;
            Ok(PairedDocument::Opened { file })
        }
    }
}
#[tauri::command]
async fn restore_documents(
    sessions: Sessions<'_>,
    folder_reg: FolderSessions<'_>,
    recent: State<'_, Arc<RecentStore>>,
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
        match blocking(move || open(path, kind)).await {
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
            Err(e) => result
                .warnings
                .push(format!("Không mở lại được {name}: {e}")),
        }
    }
    if let Some(folder_path) = saved.pdf_folder {
        let name = folder_label(&folder_path);
        match load_pdf_folder(folder_path, restored_pdf_path, &folder_reg).await {
            Ok((_, folder)) => result.pdf_folder = Some(folder),
            Err(e) => result
                .warnings
                .push(format!("Không mở lại được thư mục PDF {name}: {e}")),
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
fn google_save_service_account_config(
    raw_input: String,
    auth: State<'_, Arc<GoogleAuthManager>>,
) -> Res<AuthStatus> {
    auth.save_config(&raw_input)
}

#[tauri::command]
async fn gsheet_open(url: String, api: State<'_, Arc<GoogleSheetsApi>>) -> Res<GSheetInfo> {
    api.open(&url).await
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
async fn gsheet_update_cells(
    spreadsheet_id: String,
    sheet_title: String,
    changes: Vec<CellUpdate>,
    api: State<'_, Arc<GoogleSheetsApi>>,
) -> Res<HashMap<String, PollCell>> {
    api.update_cells(&spreadsheet_id, &sheet_title, &changes)
        .await
}

#[tauri::command]
async fn gsheet_manager_metadata(
    spreadsheet_id: String,
    include_merges: Option<bool>,
    api: State<'_, Arc<GoogleSheetsApi>>,
) -> Res<serde_json::Value> {
    api.manager_metadata(&spreadsheet_id, include_merges.unwrap_or(false)).await
}

#[tauri::command]
async fn gsheet_manager_values_get(
    spreadsheet_id: String,
    ranges: Vec<String>,
    render: String,
    api: State<'_, Arc<GoogleSheetsApi>>,
) -> Res<serde_json::Value> {
    api.manager_values_get(&spreadsheet_id, &ranges, &render).await
}

#[tauri::command]
async fn gsheet_manager_values_filter(
    spreadsheet_id: String,
    filters: Vec<serde_json::Value>,
    major_dimension: String,
    render: String,
    api: State<'_, Arc<GoogleSheetsApi>>,
) -> Res<serde_json::Value> {
    api.manager_values_filter(&spreadsheet_id, &filters, &major_dimension, &render)
        .await
}

#[tauri::command]
async fn gsheet_manager_grid_get(
    spreadsheet_id: String,
    ranges: Vec<String>,
    fields: String,
    api: State<'_, Arc<GoogleSheetsApi>>,
) -> Res<serde_json::Value> {
    api.manager_grid_get(&spreadsheet_id, &ranges, &fields).await
}

#[tauri::command]
async fn gsheet_manager_batch_update(
    spreadsheet_id: String,
    requests: Vec<serde_json::Value>,
    api: State<'_, Arc<GoogleSheetsApi>>,
) -> Res<serde_json::Value> {
    api.manager_batch_update(&spreadsheet_id, &requests).await
}

fn write_atomic_bytes(dest: &Path, bytes: &[u8]) -> Res<()> {
    let parent = dest
        .parent()
        .ok_or("Đường dẫn lưu tệp không hợp lệ.")?;
    std::fs::create_dir_all(parent)
        .map_err(|e| format!("Không tạo được thư mục lưu tệp: {e}"))?;
    let mut temp = tempfile::NamedTempFile::new_in(parent)
        .map_err(|e| format!("Không tạo được tệp tạm: {e}"))?;
    temp.write_all(bytes)
        .and_then(|_| temp.flush())
        .and_then(|_| temp.as_file().sync_all())
        .map_err(|e| format!("Không ghi được tệp: {e}"))?;
    temp.persist(dest)
        .map_err(|e| format!("Không lưu được tệp: {}", e.error))?;
    Ok(())
}

#[tauri::command]
async fn gsheet_manager_export_xlsx(
    window: WebviewWindow,
    spreadsheet_id: String,
    default_name: String,
    api: State<'_, Arc<GoogleSheetsApi>>,
) -> Res<Option<String>> {
    let chosen = AsyncFileDialog::new()
        .set_parent(&window)
        .set_title("Lưu bản sao Google Sheets (.xlsx)")
        .set_file_name(default_name)
        .add_filter("Excel", &["xlsx"])
        .save_file()
        .await;
    let Some(chosen) = chosen else {
        return Ok(None);
    };
    let bytes = api.manager_export_xlsx(&spreadsheet_id).await?;
    let path = chosen.path().to_path_buf();
    let display = path.to_string_lossy().into_owned();
    blocking(move || {
        write_atomic_bytes(&path, &bytes)?;
        Ok(Some(display))
    })
    .await
}

#[tauri::command]
async fn save_manager_file(
    window: WebviewWindow,
    default_name: String,
    filter_name: String,
    extensions: Vec<String>,
    content_base64: String,
) -> Res<Option<String>> {
    let bytes = BASE64_STANDARD
        .decode(content_base64.as_bytes())
        .map_err(|_| "Dữ liệu tệp xuất ra không hợp lệ.".to_string())?;
    let ext_refs: Vec<&str> = extensions.iter().map(String::as_str).collect();
    let mut dialog = AsyncFileDialog::new()
        .set_parent(&window)
        .set_title("Lưu tệp")
        .set_file_name(default_name);
    if !ext_refs.is_empty() {
        dialog = dialog.add_filter(&filter_name, &ext_refs);
    }
    let Some(chosen) = dialog.save_file().await else {
        return Ok(None);
    };
    let path = chosen.path().to_path_buf();
    let display = path.to_string_lossy().into_owned();
    blocking(move || {
        write_atomic_bytes(&path, &bytes)?;
        Ok(Some(display))
    })
    .await
}

#[tauri::command]
fn open_gsheet_in_browser(url: String) -> Res<()> {
    let parsed = crate::gsheet_model::parse_sheet_url(&url)?;
    let safe_url = match parsed.gid {
        Some(gid) => format!(
            "https://docs.google.com/spreadsheets/d/{}/edit#gid={gid}",
            parsed.spreadsheet_id
        ),
        None => format!(
            "https://docs.google.com/spreadsheets/d/{}/edit",
            parsed.spreadsheet_id
        ),
    };
    #[cfg(target_os = "windows")]
    {
        Command::new("rundll32.exe")
            .args(["url.dll,FileProtocolHandler", &safe_url])
            .spawn()
            .map_err(|e| format!("Không mở được trình duyệt: {e}"))?;
    }
    #[cfg(target_os = "linux")]
    {
        Command::new("xdg-open")
            .arg(&safe_url)
            .spawn()
            .map_err(|e| format!("Không mở được trình duyệt: {e}"))?;
    }
    #[cfg(target_os = "macos")]
    {
        Command::new("open")
            .arg(&safe_url)
            .spawn()
            .map_err(|e| format!("Không mở được trình duyệt: {e}"))?;
    }
    Ok(())
}

pub fn run() {
    tauri::Builder::default()
        .manage(Registry::default())
        .manage(PdfFolderRegistry::default())
        .setup(|app| {
            let data_dir = app.path().app_data_dir()?;
            let path = data_dir.join("recent-documents.json");
            app.manage(Arc::new(RecentStore::new(path)));
            #[cfg(target_os = "linux")]
            if let Some(window) = app.get_webview_window("main") {
                use webkit2gtk::{InputMethodContextExt, WebViewExt};

                window.with_webview(|webview| {
                    // Wry disables inline composition on GTK by default.
                    if let Some(context) = webview.inner().input_method_context() {
                        context.set_enable_preedit(true);
                    }
                })?;
            }

            let config_dir = if cfg!(debug_assertions) {
                PathBuf::from(env!("CARGO_MANIFEST_DIR"))
                    .parent()
                    .expect("Thiếu thư mục gốc dự án")
                    .to_path_buf()
            } else if cfg!(target_os = "linux") {
                app.path().app_config_dir()?
            } else {
                std::env::current_exe()?
                    .parent()
                    .ok_or_else(|| std::io::Error::other("Không xác định được thư mục ứng dụng"))?
                    .to_path_buf()
            };
            let auth = Arc::new(GoogleAuthManager::new(config_dir.join("google-sheet.json")));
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
            step_pdf_file,
            open_paired_document,
            reopen_document,
            remember_document,
            restore_documents,
            read_excel,
            read_pdf_range,
            save_excel,
            close_document,
            google_auth_status,
            google_save_service_account_config,
            gsheet_open,
            gsheet_read_sheet,
            gsheet_poll_sheet,
            gsheet_sheet_action,
            gsheet_grid_update,
            gsheet_update_cells,
            gsheet_manager_metadata,
            gsheet_manager_values_get,
            gsheet_manager_values_filter,
            gsheet_manager_grid_get,
            gsheet_manager_batch_update,
            gsheet_manager_export_xlsx,
            save_manager_file,
            open_gsheet_in_browser,
        ])
        .run(tauri::generate_context!())
        .expect("Không khởi động được Đối chiếu Excel · PDF");
}
