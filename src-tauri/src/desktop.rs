use crate::google_sheets::{
    self, GoogleAuthState, GoogleCatalogBatchResult, GoogleColumnsVisibilityResult,
    GooglePushResult, GoogleRegistry, GoogleRenumberSttResult, GoogleSaveResult, GoogleSheetGrid,
    GoogleSheetMeta, GoogleSyncOp, GoogleWorkbookInfo, PushSheetPayload, ServiceAccountStatus,
};
use crate::pdf_folder::{scan_excel_folder, scan_pdf_folder};
use crate::local_excel_pdf::{export_workbook_sheets_pdf, pack_pdf_parts, LocalExportControl};
use crate::workbook_io::{self, digest, extension, MAX_BOOK};
use crate::recent_files::{ActiveTableKind, DocumentKind as Kind, RecentGoogleSheet, RecentStore};
use rfd::AsyncFileDialog;
use serde::Serialize;
use std::{
    collections::HashMap,
    fs::File,
    io::{Read, Seek, SeekFrom, Write},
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
type ExcelFolderSessions<'a> = State<'a, ExcelFolderRegistry>;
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
#[derive(Default)]
struct ExcelFolderRegistry(Mutex<PdfFolderState>);
#[derive(Default)]
struct LocalPrintRegistry(Mutex<Option<(String, Arc<LocalExportControl>, bool)>>);
#[derive(Serialize)]
struct Selected {
    id: String,
    name: String,
    size: u64,
    #[serde(rename = "documentKey")]
    document_key: String,
}
#[derive(Serialize)]
struct PdfFolderEntry {
    id: String,
    name: String,
    size: u64,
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
    google_sheet: Option<RecentGoogleSheet>,
    pdf: Option<Selected>,
    pdf_folder: Option<PdfFolder>,
    excel_folder: Option<PdfFolder>,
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
            document_key: digest(document.path.to_string_lossy().as_bytes()).iter().map(|b| format!("{b:02x}")).collect(),
            id: id.clone(),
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
    let source = match kind {
        Kind::Excel if matches!(extension(&path).as_str(), "xlsx" | "xlsm") => {
            if size > MAX_BOOK {
                return Err("Workbook vượt giới hạn mở 256 MiB.".into());
            }
            Source::Excel(Mutex::new(None))
        }
        Kind::Pdf if extension(&path) == "pdf" => Source::Pdf(Mutex::new(Pdf {
            file,
            modified: meta.modified().ok(),
        })),
        _ => return Err("Phần mở rộng không phù hợp với khung đã chọn.".into()),
    };
    Ok(Document { path, size, source })
}
fn remembered_dir(recent: &Arc<RecentStore>, kind: Kind) -> Option<PathBuf> {
    let saved = recent.read().ok()?;
    let candidate = match kind {
        Kind::Excel => saved
            .excel
            .as_deref()
            .and_then(Path::parent)
            .map(Path::to_path_buf)
            .or(saved.excel_folder),
        Kind::Pdf => saved
            .pdf
            .as_deref()
            .and_then(Path::parent)
            .map(Path::to_path_buf)
            .or(saved.pdf_folder),
    };
    candidate.filter(|dir| dir.is_dir())
}
async fn select(
    window: WebviewWindow,
    sessions: Sessions<'_>,
    recent: State<'_, Arc<RecentStore>>,
    kind: Kind,
) -> Res<Option<Selected>> {
    let store = recent.inner().clone();
    let initial_dir = blocking(move || Ok(remembered_dir(&store, kind))).await?;
    let mut dialog = AsyncFileDialog::new().set_parent(&window);
    if let Some(dir) = initial_dir {
        dialog = dialog.set_directory(dir);
    }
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
async fn select_excel(
    window: WebviewWindow,
    sessions: Sessions<'_>,
    recent: State<'_, Arc<RecentStore>>,
) -> Res<Option<Selected>> {
    select(window, sessions, recent, Kind::Excel).await
}
#[tauri::command]
async fn select_pdf(
    window: WebviewWindow,
    sessions: Sessions<'_>,
    recent: State<'_, Arc<RecentStore>>,
) -> Res<Option<Selected>> {
    select(window, sessions, recent, Kind::Pdf).await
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
        store.remember(kind, &doc.path).map_err(|e| format!("Không nhớ được tệp cho lần mở sau: {e}"))
    }).await
}
async fn load_folder_entries(
    dir: PathBuf,
    active_path: Option<PathBuf>,
    state_mutex: &Mutex<PdfFolderState>,
    kind: Kind,
) -> Res<(PathBuf, PdfFolder)> {
    let kind_label = match kind {
        Kind::Excel => "Excel",
        Kind::Pdf => "PDF",
    };
    let (canonical_dir, discovered) = blocking(move || {
        let canonical = dir
            .canonicalize()
            .map_err(|e| format!("Mở thư mục {kind_label}: {e}"))?;
        let entries = match kind {
            Kind::Excel => scan_excel_folder(&canonical),
            Kind::Pdf => scan_pdf_folder(&canonical),
        }
        .map_err(|e| format!("Đọc thư mục {kind_label}: {e}"))?;
        Ok((canonical, entries))
    })
    .await?;

    let mut map = HashMap::with_capacity(discovered.len());
    let mut entries = Vec::with_capacity(discovered.len());
    let mut active_entry_id = None;
    for item in discovered {
        let id = Uuid::new_v4().to_string();
        if active_entry_id.is_none()
            && active_path
                .as_ref()
                .is_some_and(|active| *active == item.path)
        {
            active_entry_id = Some(id.clone());
        }
        map.insert(id.clone(), item.path);
        entries.push(PdfFolderEntry {
            id,
            name: item.name,
            size: item.size,
        });
    }

    {
        let mut state = state_mutex.lock().map_err(lock_err)?;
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
fn active_doc_path(active_id: Option<String>, sessions: &Registry, kind: Kind) -> Option<PathBuf> {
    let id = active_id?;
    let doc = sessions.get(&id).ok()?;
    let matches_kind = match kind {
        Kind::Excel => matches!(doc.source, Source::Excel(_)),
        Kind::Pdf => matches!(doc.source, Source::Pdf(_)),
    };
    matches_kind.then(|| doc.path.clone())
}
#[tauri::command]
async fn select_pdf_folder(
    window: WebviewWindow,
    active_pdf_id: Option<String>,
    sessions: Sessions<'_>,
    folder_reg: FolderSessions<'_>,
    recent: State<'_, Arc<RecentStore>>,
) -> Res<Option<PdfFolder>> {
    let store = recent.inner().clone();
    let initial_dir = blocking(move || Ok(remembered_dir(&store, Kind::Pdf))).await?;
    let mut dialog = AsyncFileDialog::new()
        .set_parent(&window)
        .set_title("Chọn thư mục chứa PDF");
    if let Some(dir) = initial_dir {
        dialog = dialog.set_directory(dir);
    }
    let picked = dialog.pick_folder().await;
    let Some(picked) = picked else {
        return Ok(None);
    };
    let active_path = active_doc_path(active_pdf_id, &sessions, Kind::Pdf);
    let (canonical_dir, folder) =
        load_folder_entries(picked.path().to_path_buf(), active_path, &folder_reg.0, Kind::Pdf)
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
) -> Res<Option<PdfFolder>> {
    let current_dir = folder_reg.0.lock().map_err(lock_err)?.folder.clone();
    let Some(dir) = current_dir else {
        return Ok(None);
    };
    let active_path = active_doc_path(active_pdf_id, &sessions, Kind::Pdf);
    let (_, folder) = load_folder_entries(dir, active_path, &folder_reg.0, Kind::Pdf).await?;
    Ok(Some(folder))
}
#[tauri::command]
async fn open_pdf_parent_folder(
    active_pdf_id: String,
    sessions: Sessions<'_>,
    folder_reg: FolderSessions<'_>,
    recent: State<'_, Arc<RecentStore>>,
) -> Res<Option<PdfFolder>> {
    let Some(active_path) = active_doc_path(Some(active_pdf_id), &sessions, Kind::Pdf) else {
        return Ok(None);
    };
    let Some(parent) = active_path.parent().map(Path::to_path_buf) else {
        return Ok(None);
    };
    let (canonical_dir, folder) =
        load_folder_entries(parent, Some(active_path), &folder_reg.0, Kind::Pdf).await?;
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
        .ok_or_else(|| "Tệp PDF không còn trong danh sách thư mục. Hãy làm mới thư mục.".to_string())?;
    sessions.add(blocking(move || open(path, Kind::Pdf)).await?)
}
#[tauri::command]
async fn select_excel_folder(
    window: WebviewWindow,
    active_excel_id: Option<String>,
    sessions: Sessions<'_>,
    excel_folder_reg: ExcelFolderSessions<'_>,
    recent: State<'_, Arc<RecentStore>>,
) -> Res<Option<PdfFolder>> {
    let store = recent.inner().clone();
    let initial_dir = blocking(move || Ok(remembered_dir(&store, Kind::Excel))).await?;
    let mut dialog = AsyncFileDialog::new()
        .set_parent(&window)
        .set_title("Chọn thư mục chứa Excel");
    if let Some(dir) = initial_dir {
        dialog = dialog.set_directory(dir);
    }
    let picked = dialog.pick_folder().await;
    let Some(picked) = picked else {
        return Ok(None);
    };
    let active_path = active_doc_path(active_excel_id, &sessions, Kind::Excel);
    let (canonical_dir, folder) = load_folder_entries(
        picked.path().to_path_buf(),
        active_path,
        &excel_folder_reg.0,
        Kind::Excel,
    )
    .await?;
    let store = recent.inner().clone();
    let _ = blocking(move || {
        store
            .remember_excel_folder(&canonical_dir)
            .map_err(|e| e.to_string())
    })
    .await;
    Ok(Some(folder))
}
#[tauri::command]
async fn refresh_excel_folder(
    active_excel_id: Option<String>,
    sessions: Sessions<'_>,
    excel_folder_reg: ExcelFolderSessions<'_>,
) -> Res<Option<PdfFolder>> {
    let current_dir = excel_folder_reg.0.lock().map_err(lock_err)?.folder.clone();
    let Some(dir) = current_dir else {
        return Ok(None);
    };
    let active_path = active_doc_path(active_excel_id, &sessions, Kind::Excel);
    let (_, folder) =
        load_folder_entries(dir, active_path, &excel_folder_reg.0, Kind::Excel).await?;
    Ok(Some(folder))
}
#[tauri::command]
async fn open_excel_parent_folder(
    active_excel_id: String,
    sessions: Sessions<'_>,
    excel_folder_reg: ExcelFolderSessions<'_>,
    recent: State<'_, Arc<RecentStore>>,
) -> Res<Option<PdfFolder>> {
    let Some(active_path) = active_doc_path(Some(active_excel_id), &sessions, Kind::Excel) else {
        return Ok(None);
    };
    let Some(parent) = active_path.parent().map(Path::to_path_buf) else {
        return Ok(None);
    };
    let (canonical_dir, folder) =
        load_folder_entries(parent, Some(active_path), &excel_folder_reg.0, Kind::Excel).await?;
    let store = recent.inner().clone();
    let _ = blocking(move || {
        store
            .remember_excel_folder(&canonical_dir)
            .map_err(|e| e.to_string())
    })
    .await;
    Ok(Some(folder))
}
#[tauri::command]
async fn open_excel_entry(
    entry_id: String,
    excel_folder_reg: ExcelFolderSessions<'_>,
    sessions: Sessions<'_>,
) -> Res<Selected> {
    let path = excel_folder_reg
        .0
        .lock()
        .map_err(lock_err)?
        .entries
        .get(&entry_id)
        .cloned()
        .ok_or_else(|| "Tệp Excel không còn trong danh sách thư mục. Hãy làm mới thư mục.".to_string())?;
    sessions.add(blocking(move || open(path, Kind::Excel)).await?)
}
#[tauri::command]
async fn restore_documents(
    sessions: Sessions<'_>,
    folder_reg: FolderSessions<'_>,
    excel_folder_reg: ExcelFolderSessions<'_>,
    recent: State<'_, Arc<RecentStore>>,
) -> Res<Restored> {
    let store = recent.inner().clone();
    let saved = blocking(move || store.read().map_err(|e| format!("Không đọc được danh sách tệp lần trước: {e}"))).await?;
    let mut result = Restored::default();
    let mut restored_pdf_path = None;
    let mut restored_excel_path = None;
    let excel_to_restore = if saved.active_table == ActiveTableKind::Google {
        result.google_sheet = saved.google_sheet;
        None
    } else {
        saved.excel
    };
    for (kind, path) in [(Kind::Excel, excel_to_restore), (Kind::Pdf, saved.pdf)] {
        let Some(path) = path else { continue };
        let name = label(&path);
        match blocking(move || open(path, kind)).await {
            Ok(doc) => {
                if kind == Kind::Pdf {
                    restored_pdf_path = Some(doc.path.clone());
                } else {
                    restored_excel_path = Some(doc.path.clone());
                }
                match sessions.add(doc) {
                    Ok(file) => match kind {
                        Kind::Excel => result.excel = Some(file),
                        Kind::Pdf => result.pdf = Some(file),
                    },
                    Err(e) => result.warnings.push(format!("Không mở lại được {name}: {e}")),
                }
            }
            Err(e) => result.warnings.push(format!("Không mở lại được {name}: {e}")),
        }
    }
    if let Some(folder_path) = saved.pdf_folder {
        let name = folder_label(&folder_path);
        match load_folder_entries(folder_path, restored_pdf_path, &folder_reg.0, Kind::Pdf).await {
            Ok((_, folder)) => result.pdf_folder = Some(folder),
            Err(e) => result
                .warnings
                .push(format!("Không mở lại được thư mục PDF {name}: {e}")),
        }
    }
    if let Some(folder_path) = saved.excel_folder {
        let name = folder_label(&folder_path);
        match load_folder_entries(folder_path, restored_excel_path, &excel_folder_reg.0, Kind::Excel).await {
            Ok((_, folder)) => result.excel_folder = Some(folder),
            Err(e) => result
                .warnings
                .push(format!("Không mở lại được thư mục Excel {name}: {e}")),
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
    let force_overwrite = headers
        .get("x-force-overwrite")
        .and_then(|v| v.to_str().ok())
        == Some("1");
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
        let (name, backup) = workbook_io::save_with_options(
            &doc.path,
            expected,
            &requested,
            copy,
            force_overwrite,
            &bytes,
        )?;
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
async fn gsheet_auth_status(
    recent: State<'_, Arc<RecentStore>>,
) -> Res<ServiceAccountStatus> {
    let store = recent.inner().clone();
    blocking(move || Ok(google_sheets::auth_status(&store))).await
}

#[tauri::command]
async fn gsheet_select_service_account(
    window: WebviewWindow,
    recent: State<'_, Arc<RecentStore>>,
    auth: State<'_, Arc<GoogleAuthState>>,
) -> Res<Option<ServiceAccountStatus>> {
    let picked = AsyncFileDialog::new()
        .set_parent(&window)
        .set_title("Chọn tệp khóa Google Service Account (.json)")
        .add_filter("Service Account JSON", &["json"])
        .pick_file()
        .await;
    let Some(picked) = picked else {
        return Ok(None);
    };
    let path = picked.path().to_path_buf();
    let store = recent.inner().clone();
    let auth_state = auth.inner().clone();
    blocking(move || google_sheets::set_service_account_file(&path, &store, &auth_state).map(Some)).await
}

#[tauri::command]
async fn gsheet_recent_list(
    recent: State<'_, Arc<RecentStore>>,
) -> Res<Vec<RecentGoogleSheet>> {
    let store = recent.inner().clone();
    blocking(move || {
        store
            .read()
            .map(|r| r.recent_google_sheets)
            .map_err(|e| format!("Không đọc được danh sách Google Sheets gần đây: {e}"))
    })
    .await
}

#[tauri::command]
async fn gsheet_open(
    url_or_id: String,
    gid: Option<i64>,
    remember_active: Option<bool>,
    recent: State<'_, Arc<RecentStore>>,
    auth: State<'_, Arc<GoogleAuthState>>,
    gsheets: State<'_, Arc<GoogleRegistry>>,
) -> Res<GoogleWorkbookInfo> {
    let store = recent.inner().clone();
    let auth_state = auth.inner().clone();
    let reg = gsheets.inner().clone();
    blocking(move || google_sheets::open_spreadsheet(&url_or_id, gid, remember_active.unwrap_or(true), &store, &auth_state, &reg)).await
}

#[tauri::command]
async fn gsheet_remember_active(
    session_id: String,
    active_gid: Option<i64>,
    recent: State<'_, Arc<RecentStore>>,
    gsheets: State<'_, Arc<GoogleRegistry>>,
) -> Res<()> {
    let store = recent.inner().clone();
    let reg = gsheets.inner().clone();
    blocking(move || google_sheets::remember_active_session(&session_id, active_gid, &store, &reg)).await
}

#[tauri::command]
async fn gsheet_reopen(
    session_id: String,
    active_gid: Option<i64>,
    recent: State<'_, Arc<RecentStore>>,
    auth: State<'_, Arc<GoogleAuthState>>,
    gsheets: State<'_, Arc<GoogleRegistry>>,
) -> Res<GoogleWorkbookInfo> {
    let store = recent.inner().clone();
    let auth_state = auth.inner().clone();
    let reg = gsheets.inner().clone();
    blocking(move || google_sheets::reopen_session(&session_id, active_gid, &store, &auth_state, &reg)).await
}

#[tauri::command]
fn gsheet_close(session_id: String, gsheets: State<'_, Arc<GoogleRegistry>>) -> Res<()> {
    google_sheets::close_session(&session_id, gsheets.inner());
    Ok(())
}

#[tauri::command]
async fn gsheet_remember_tab(
    spreadsheet_id: String,
    gid: i64,
    recent: State<'_, Arc<RecentStore>>,
) -> Res<()> {
    let store = recent.inner().clone();
    blocking(move || {
        store
            .remember_google_tab(&spreadsheet_id, gid)
            .map_err(|e| format!("Không lưu được tab hiện tại: {e}"))
    })
    .await
}

#[tauri::command]
async fn gsheet_read_sheet(
    session_id: String,
    gid: i64,
    recent: State<'_, Arc<RecentStore>>,
    auth: State<'_, Arc<GoogleAuthState>>,
    gsheets: State<'_, Arc<GoogleRegistry>>,
) -> Res<GoogleSheetGrid> {
    let store = recent.inner().clone();
    let auth_state = auth.inner().clone();
    let reg = gsheets.inner().clone();
    blocking(move || google_sheets::read_sheet_grid(&session_id, gid, &store, &auth_state, &reg)).await
}
#[tauri::command]
async fn gsheet_refresh_meta(
    session_id: String,
    recent: State<'_, Arc<RecentStore>>,
    auth: State<'_, Arc<GoogleAuthState>>,
    gsheets: State<'_, Arc<GoogleRegistry>>,
) -> Res<Vec<GoogleSheetMeta>> {
    let store = recent.inner().clone();
    let auth_state = auth.inner().clone();
    let reg = gsheets.inner().clone();
    blocking(move || google_sheets::refresh_session_meta(&session_id, &store, &auth_state, &reg)).await
}

#[tauri::command]
async fn gsheet_save(
    session_id: String,
    ops: Vec<GoogleSyncOp>,
    recent: State<'_, Arc<RecentStore>>,
    auth: State<'_, Arc<GoogleAuthState>>,
    gsheets: State<'_, Arc<GoogleRegistry>>,
) -> Res<GoogleSaveResult> {
    let store = recent.inner().clone();
    let auth_state = auth.inner().clone();
    let reg = gsheets.inner().clone();
    blocking(move || google_sheets::save_sync_ops(&session_id, ops, &store, &auth_state, &reg)).await
}

#[tauri::command]
async fn gsheet_format_catalog_many(
    session_id: String,
    sheet_ids: Vec<String>,
    black_text: Option<bool>,
    white_background: Option<bool>,
    clear_notes: Option<bool>,
    extra_cols: Option<String>,
    recent: State<'_, Arc<RecentStore>>,
    auth: State<'_, Arc<GoogleAuthState>>,
    gsheets: State<'_, Arc<GoogleRegistry>>,
) -> Res<GoogleCatalogBatchResult> {
    let store = recent.inner().clone();
    let auth_state = auth.inner().clone();
    let reg = gsheets.inner().clone();
    let opts = google_sheets::GoogleCatalogFormatOptions {
        black_text: black_text.unwrap_or(false),
        white_background: white_background.unwrap_or(false),
        clear_notes: clear_notes.unwrap_or(false),
        extra_cols,
    };
    blocking(move || {
        google_sheets::format_catalog_many(&session_id, sheet_ids, opts, &store, &auth_state, &reg)
    })
    .await
}

#[tauri::command]
async fn gsheet_set_tab_colors_many(
    session_id: String,
    sheet_ids: Vec<String>,
    color: String,
    recent: State<'_, Arc<RecentStore>>,
    auth: State<'_, Arc<GoogleAuthState>>,
    gsheets: State<'_, Arc<GoogleRegistry>>,
) -> Res<google_sheets::GoogleTabColorBatchResult> {
    let store = recent.inner().clone();
    let auth_state = auth.inner().clone();
    let reg = gsheets.inner().clone();
    blocking(move || {
        google_sheets::set_tab_colors_many(&session_id, sheet_ids, color, &store, &auth_state, &reg)
    })
    .await
}

#[tauri::command]
async fn gsheet_list_target_tabs(
    target_url_or_id: String,
    recent: State<'_, Arc<RecentStore>>,
    auth: State<'_, Arc<GoogleAuthState>>,
) -> Res<google_sheets::GoogleTargetTabsResult> {
    let store = recent.inner().clone();
    let auth_state = auth.inner().clone();
    blocking(move || google_sheets::list_target_tab_names(&target_url_or_id, &store, &auth_state))
        .await
}

#[tauri::command]
async fn gsheet_renumber_stt_many(
    session_id: String,
    sheet_ids: Vec<String>,
    recent: State<'_, Arc<RecentStore>>,
    auth: State<'_, Arc<GoogleAuthState>>,
    gsheets: State<'_, Arc<GoogleRegistry>>,
) -> Res<GoogleRenumberSttResult> {
    let store = recent.inner().clone();
    let auth_state = auth.inner().clone();
    let reg = gsheets.inner().clone();
    blocking(move || {
        google_sheets::renumber_stt_many(&session_id, sheet_ids, &store, &auth_state, &reg)
    })
    .await
}

#[tauri::command]
async fn gsheet_set_columns_visible_many(
    session_id: String,
    sheet_ids: Vec<String>,
    cols: Vec<u32>,
    visible: bool,
    recent: State<'_, Arc<RecentStore>>,
    auth: State<'_, Arc<GoogleAuthState>>,
    gsheets: State<'_, Arc<GoogleRegistry>>,
) -> Res<GoogleColumnsVisibilityResult> {
    let store = recent.inner().clone();
    let auth_state = auth.inner().clone();
    let reg = gsheets.inner().clone();
    blocking(move || {
        google_sheets::set_columns_visible_many(
            &session_id,
            sheet_ids,
            cols,
            visible,
            &store,
            &auth_state,
            &reg,
        )
    })
    .await
}

#[tauri::command]
async fn gsheet_push_sheets(
    target_url_or_id: String,
    sheets: Vec<PushSheetPayload>,
    overwrite: bool,
    catalog_format: bool,
    recent: State<'_, Arc<RecentStore>>,
    auth: State<'_, Arc<GoogleAuthState>>,
) -> Res<GooglePushResult> {
    let store = recent.inner().clone();
    let auth_state = auth.inner().clone();
    blocking(move || {
        google_sheets::push_sheets_to_google(
            &target_url_or_id,
            sheets,
            overwrite,
            catalog_format,
            &store,
            &auth_state,
        )
    })
    .await
}

#[tauri::command]
async fn gsheet_export_pdf(
    session_id: String,
    gid: i64,
    recent: State<'_, Arc<RecentStore>>,
    auth: State<'_, Arc<GoogleAuthState>>,
    gsheets: State<'_, Arc<GoogleRegistry>>,
) -> Res<Response> {
    let store=recent.inner().clone();let auth_state=auth.inner().clone();let reg=gsheets.inner().clone();
    blocking(move || google_sheets::export_sheet_pdf(&session_id,gid,&store,&auth_state,&reg).map(Response::new)).await
}

#[tauri::command]
fn begin_local_pdf_export(control: State<'_, Arc<LocalPrintRegistry>>) -> Res<String> {
    let mut active=control.0.lock().map_err(lock_err)?;
    if active.is_some(){return Err("Một lượt xuất PDF khác vẫn đang chạy.".into());}
    let id=Uuid::new_v4().to_string();
    *active=Some((id.clone(),Arc::new(LocalExportControl::default()),false));
    Ok(id)
}

#[tauri::command]
fn cancel_local_pdf_export(job_id: String, control: State<'_, Arc<LocalPrintRegistry>>) -> Res<()> {
    let active=control.0.lock().map_err(lock_err)?;
    if let Some((id,task,_))=active.as_ref(){if *id==job_id {task.cancel();}}
    Ok(())
}

#[derive(Clone,Serialize)]
#[serde(rename_all="camelCase")]
struct LocalPrintProgress { job_id:String,done:usize,total:usize,name:String }

#[tauri::command]
async fn export_local_pdf_sheets(
    window: WebviewWindow,
    document_id: String,
    job_id: String,
    sheet_names: Vec<String>,
    concurrency: usize,
    sessions: Sessions<'_>,
    control: State<'_, Arc<LocalPrintRegistry>>,
) -> Res<Response> {
    let reg=control.inner().clone();
    let task={
        let mut active=reg.0.lock().map_err(lock_err)?;
        match active.as_mut(){Some((id,task,started)) if *id==job_id && !*started=>{*started=true;task.clone()},_=>return Err("Lượt xuất PDF không còn hiệu lực hoặc đã bắt đầu.".into())}
    };
    let doc=match sessions.get(&document_id){Ok(doc)=>doc,Err(e)=>{
        if let Ok(mut active)=reg.0.lock(){if active.as_ref().is_some_and(|(id,_,_)|*id==job_id){*active=None;}}
        return Err(e);
    }};
    let event_id=job_id.clone();
    let result=blocking(move || {
        if sheet_names.is_empty()||sheet_names.len()>500||sheet_names.iter().any(|n|n.is_empty()||n.chars().count()>31){return Err("Danh sách sheet in không hợp lệ (tối đa 500 sheet).".into());}
        let expected=match &doc.source {Source::Excel(baseline)=>*baseline.lock().map_err(lock_err)?,_=>return Err("Tài liệu hiện tại không phải Excel.".into())}.ok_or("Hãy mở lại file Excel trước khi xuất PDF.")?;
        let mut bytes=Vec::new();
        File::open(&doc.path).and_then(|f|f.take(MAX_BOOK+1).read_to_end(&mut bytes)).map_err(|e|format!("Không đọc được Excel: {e}"))?;
        if bytes.len() as u64>MAX_BOOK||digest(&bytes)!=expected{return Err("File Excel đã thay đổi bên ngoài. Hãy tải lại trước khi in.".into());}
        let temp=tempfile::tempdir().map_err(|e|format!("Không tạo được thư mục tạm: {e}"))?;
        let ext=doc.path.extension().and_then(|s|s.to_str()).filter(|s|s.eq_ignore_ascii_case("xlsm")).unwrap_or("xlsx");
        let copy=temp.path().join(format!("source.{ext}"));
        std::fs::write(&copy,&bytes).map_err(|e|format!("Không tạo được bản sao tạm: {e}"))?;
        let parts=export_workbook_sheets_pdf(&copy,&sheet_names,concurrency,&task,|done,total,name|{
            let _=window.emit("local-duplex-progress",LocalPrintProgress{job_id:event_id.clone(),done,total,name:name.to_string()});
        })?;
        pack_pdf_parts(&parts).map(Response::new)
    }).await;
    if let Ok(mut active)=reg.0.lock(){if active.as_ref().is_some_and(|(id,_,_)|*id==job_id){*active=None;}}
    result
}

#[tauri::command]
fn finish_local_pdf_export(job_id:String, control:State<'_,Arc<LocalPrintRegistry>>) -> Res<()> {
    let mut active=control.0.lock().map_err(lock_err)?;
    if active.as_ref().is_some_and(|(id,_,started)|*id==job_id && !*started){*active=None;}
    Ok(())
}

#[tauri::command]
async fn save_duplex_pdf(window:WebviewWindow,request:Request<'_>) -> Res<Option<String>> {
    let InvokeBody::Raw(raw)=request.body() else{return Err("Thiếu dữ liệu PDF.".into());};
    if raw.len()>256*1024*1024||!raw.starts_with(b"%PDF"){return Err("PDF không hợp lệ hoặc vượt 256 MiB.".into());}
    let Some(chosen)=AsyncFileDialog::new().set_parent(&window).set_title("Lưu PDF in hai mặt").set_file_name("in_hai_mat.pdf").add_filter("PDF",&["pdf"]).save_file().await else{return Ok(None);};
    let mut path=chosen.path().to_path_buf();if path.extension().is_none(){path.set_extension("pdf");}
    let bytes=raw.to_vec();
    blocking(move || {
        let parent=path.parent().ok_or("Thư mục lưu không hợp lệ.")?;
        let mut staged=tempfile::NamedTempFile::new_in(parent).map_err(|e|format!("Không tạo được tệp tạm: {e}"))?;
        staged.write_all(&bytes).map_err(|e|e.to_string())?;staged.flush().map_err(|e|e.to_string())?;staged.as_file().sync_all().map_err(|e|e.to_string())?;
        staged.persist_noclobber(&path).map_err(|e|format!("Không lưu PDF (tệp có thể đã tồn tại): {}",e.error))?;
        Ok(Some(path.to_string_lossy().into_owned()))
    }).await
}

#[tauri::command]
async fn gsheet_save_copy(
    window: WebviewWindow,
    request: Request<'_>,
) -> Res<Option<Saved>> {
    let raw_suggested = request
        .headers()
        .get("x-suggested-name")
        .and_then(|v| v.to_str().ok())
        .unwrap_or("google_sheets");
    let suggested = google_sheets::decode_uri_component(raw_suggested);
    let clean_stem: String = suggested
        .chars()
        .map(|c| {
            if matches!(c, '<' | '>' | ':' | '"' | '/' | '\\' | '|' | '?' | '*') || c.is_control() {
                '_'
            } else {
                c
            }
        })
        .collect();
    let file_name = format!(
        "{}_ban_sao.xlsx",
        if clean_stem.trim().is_empty() {
            "google_sheets"
        } else {
            clean_stem.trim()
        }
    );
    let InvokeBody::Raw(raw) = request.body() else {
        return Err("Thiếu dữ liệu Excel nhị phân.".into());
    };
    if raw.is_empty() || raw.len() as u64 > MAX_BOOK {
        return Err("Kích thước workbook không hợp lệ (tối đa 256 MiB).".into());
    }
    let chosen = AsyncFileDialog::new()
        .set_parent(&window)
        .set_title("Lưu bản sao Excel từ Google Sheets")
        .set_file_name(file_name)
        .add_filter("Excel", &["xlsx"])
        .save_file()
        .await;
    let Some(chosen) = chosen else {
        return Ok(None);
    };
    let mut target = chosen.path().to_path_buf();
    if target.extension().is_none() {
        target.set_extension("xlsx");
    }
    let bytes = raw.to_vec();
    blocking(move || {
        let mut archive = zip::ZipArchive::new(std::io::Cursor::new(&bytes))
            .map_err(|e| format!("Gói XLSX xuất ra không hợp lệ: {e}"))?;
        for req_entry in ["[Content_Types].xml", "xl/workbook.xml"] {
            archive
                .by_name(req_entry)
                .map_err(|_| format!("Gói XLSX thiếu thành phần bắt buộc: {req_entry}"))?;
        }
        let parent = target
            .parent()
            .ok_or("Thư mục lưu bản sao không hợp lệ.")?;
        let mut staged = tempfile::NamedTempFile::new_in(parent)
            .map_err(|e| format!("Không tạo được tệp tạm: {e}"))?;
        staged.write_all(&bytes).map_err(|e| e.to_string())?;
        staged.flush().map_err(|e| e.to_string())?;
        staged
            .as_file()
            .sync_all()
            .map_err(|e| e.to_string())?;
        staged
            .persist(&target)
            .map_err(|e| format!("Không lưu được bản sao: {}", e.error))?;
        Ok(Some(Saved {
            name: label(&target),
            backup: None,
        }))
    })
    .await
}

#[tauri::command]
async fn gsheet_list_comments(
    session_id: String,
    recent: State<'_, Arc<RecentStore>>,
    auth: State<'_, Arc<GoogleAuthState>>,
    g_reg: State<'_, Arc<GoogleRegistry>>,
) -> Res<Vec<google_sheets::GoogleCommentItem>> {
    let store = recent.inner().clone();
    let auth_st = auth.inner().clone();
    let reg = g_reg.inner().clone();
    blocking(move || google_sheets::list_comments(&session_id, &store, &auth_st, &reg)).await
}
#[tauri::command]
async fn gsheet_add_comment(
    session_id: String,
    content: String,
    sheet_name: String,
    cell_addr: String,
    quoted_text: String,
    recent: State<'_, Arc<RecentStore>>,
    auth: State<'_, Arc<GoogleAuthState>>,
    g_reg: State<'_, Arc<GoogleRegistry>>,
) -> Res<google_sheets::GoogleCommentItem> {
    let store = recent.inner().clone();
    let auth_st = auth.inner().clone();
    let reg = g_reg.inner().clone();
    blocking(move || {
        google_sheets::add_comment(
            &session_id,
            &content,
            &sheet_name,
            &cell_addr,
            &quoted_text,
            &store,
            &auth_st,
            &reg,
        )
    })
    .await
}
#[tauri::command]
async fn gsheet_reply_comment(
    session_id: String,
    comment_id: String,
    content: String,
    action: String,
    recent: State<'_, Arc<RecentStore>>,
    auth: State<'_, Arc<GoogleAuthState>>,
    g_reg: State<'_, Arc<GoogleRegistry>>,
) -> Res<google_sheets::GoogleCommentReply> {
    let store = recent.inner().clone();
    let auth_st = auth.inner().clone();
    let reg = g_reg.inner().clone();
    blocking(move || {
        google_sheets::reply_comment(&session_id, &comment_id, &content, &action, &store, &auth_st, &reg)
    })
    .await
}
#[tauri::command]
async fn gsheet_delete_comment(
    session_id: String,
    comment_id: String,
    recent: State<'_, Arc<RecentStore>>,
    auth: State<'_, Arc<GoogleAuthState>>,
    g_reg: State<'_, Arc<GoogleRegistry>>,
) -> Res<()> {
    let store = recent.inner().clone();
    let auth_st = auth.inner().clone();
    let reg = g_reg.inner().clone();
    blocking(move || google_sheets::delete_comment(&session_id, &comment_id, &store, &auth_st, &reg)).await
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct DailyLogData {
    path: String,
    text: String,
}
fn resolve_daily_log_path(store: &RecentStore) -> Res<PathBuf> {
    let saved = store.read().unwrap_or_default();
    if let Some(custom) = saved.daily_log_path {
        return Ok(custom);
    }
    let dir = store
        .app_data_dir()
        .ok_or_else(|| "Không xác định được thư mục lưu log báo cáo.".to_string())?;
    Ok(dir.join("daily-report-log.txt"))
}
fn write_atomic_txt(path: &Path, text: &str) -> Res<()> {
    let parent = path
        .parent()
        .ok_or_else(|| "Đường dẫn file log không hợp lệ.".to_string())?;
    std::fs::create_dir_all(parent).map_err(|e| format!("Không tạo được thư mục log: {e}"))?;
    let mut staged = tempfile::NamedTempFile::new_in(parent)
        .map_err(|e| format!("Không tạo được file tạm log: {e}"))?;
    staged
        .write_all(text.as_bytes())
        .map_err(|e| format!("Không ghi được log báo cáo: {e}"))?;
    staged
        .as_file()
        .sync_all()
        .map_err(|e| format!("Không đồng bộ được log báo cáo: {e}"))?;
    staged
        .persist(path)
        .map_err(|e| format!("Không lưu được file log báo cáo: {}", e.error))?;
    Ok(())
}
#[tauri::command]
async fn read_daily_report_log(recent: State<'_, Arc<RecentStore>>) -> Res<DailyLogData> {
    let store = recent.inner().clone();
    blocking(move || {
        let path = resolve_daily_log_path(&store)?;
        let text = match std::fs::read_to_string(&path) {
            Ok(content) => content,
            Err(err) if err.kind() == std::io::ErrorKind::NotFound => String::new(),
            Err(err) => return Err(format!("Không đọc được file log {}: {err}", path.display())),
        };
        Ok(DailyLogData {
            path: path.to_string_lossy().into_owned(),
            text,
        })
    })
    .await
}
#[tauri::command]
async fn write_daily_report_log(text: String, recent: State<'_, Arc<RecentStore>>) -> Res<String> {
    let store = recent.inner().clone();
    blocking(move || {
        let path = resolve_daily_log_path(&store)?;
        write_atomic_txt(&path, &text)?;
        Ok(path.to_string_lossy().into_owned())
    })
    .await
}
#[tauri::command]
async fn select_daily_report_log(
    window: WebviewWindow,
    create_new: bool,
    recent: State<'_, Arc<RecentStore>>,
) -> Res<Option<DailyLogData>> {
    let store = recent.inner().clone();
    let current = blocking(move || resolve_daily_log_path(&store)).await.ok();
    let mut dialog = AsyncFileDialog::new()
        .set_parent(&window)
        .add_filter("Log báo cáo (.txt)", &["txt"]);
    if let Some(dir) = current.as_deref().and_then(Path::parent).filter(|d| d.is_dir()) {
        dialog = dialog.set_directory(dir);
    }
    let picked = if create_new {
        dialog
            .set_title("Chọn nơi lưu file log báo cáo (.txt)")
            .set_file_name("daily-report-log.txt")
            .save_file()
            .await
    } else {
        dialog
            .set_title("Chọn file log báo cáo (.txt) để đọc & đồng bộ")
            .pick_file()
            .await
    };
    let Some(picked) = picked else {
        return Ok(None);
    };
    let path = picked.path().to_path_buf();
    let store = recent.inner().clone();
    blocking(move || {
        let text = match std::fs::read_to_string(&path) {
            Ok(content) => content,
            Err(err) if err.kind() == std::io::ErrorKind::NotFound => String::new(),
            Err(err) => return Err(format!("Không đọc được file log {}: {err}", path.display())),
        };
        store
            .remember_daily_log_path(Some(&path))
            .map_err(|e| format!("Không lưu được đường dẫn file log: {e}"))?;
        Ok(Some(DailyLogData {
            path: path.to_string_lossy().into_owned(),
            text,
        }))
    })
    .await
}
#[tauri::command]
async fn import_daily_report_log(
    window: WebviewWindow,
    recent: State<'_, Arc<RecentStore>>,
) -> Res<Option<DailyLogData>> {
    let store = recent.inner().clone();
    let current = blocking(move || resolve_daily_log_path(&store)).await.ok();
    let mut dialog = AsyncFileDialog::new()
        .set_parent(&window)
        .set_title("Nhập thêm dữ liệu từ file log (.txt)")
        .add_filter("Log báo cáo (.txt)", &["txt"]);
    if let Some(dir) = current.as_deref().and_then(Path::parent).filter(|d| d.is_dir()) {
        dialog = dialog.set_directory(dir);
    }
    let Some(picked) = dialog.pick_file().await else {
        return Ok(None);
    };
    let path = picked.path().to_path_buf();
    blocking(move || {
        let text = std::fs::read_to_string(&path)
            .map_err(|e| format!("Không đọc được file log {}: {e}", path.display()))?;
        Ok(Some(DailyLogData {
            path: path.to_string_lossy().into_owned(),
            text,
        }))
    })
    .await
}

pub fn run() {
    tauri::Builder::default()
        .manage(Registry::default())
        .manage(PdfFolderRegistry::default())
        .manage(ExcelFolderRegistry::default())
        .manage(Arc::new(GoogleAuthState::default()))
        .manage(Arc::new(GoogleRegistry::default()))
        .manage(Arc::new(LocalPrintRegistry::default()))
        .setup(|app| {
            let path = app.path().app_data_dir()?.join("recent-documents.json");
            app.manage(Arc::new(RecentStore::new(path)));
            Ok(())
        })
        .invoke_handler(tauri::generate_handler![
            select_excel,
            select_pdf,
            select_pdf_folder,
            refresh_pdf_folder,
            open_pdf_parent_folder,
            open_pdf_entry,
            select_excel_folder,
            refresh_excel_folder,
            open_excel_parent_folder,
            open_excel_entry,
            reopen_document,
            remember_document,
            restore_documents,
            read_excel,
            read_pdf_range,
            save_excel,
            close_document,
            gsheet_auth_status,
            gsheet_select_service_account,
            gsheet_recent_list,
            gsheet_open,
            gsheet_remember_active,
            gsheet_reopen,
            gsheet_close,
            gsheet_remember_tab,
            gsheet_read_sheet,
            gsheet_refresh_meta,
            gsheet_save,
            gsheet_format_catalog_many,
            gsheet_renumber_stt_many,
            gsheet_set_columns_visible_many,
            gsheet_set_tab_colors_many,
            gsheet_list_target_tabs,
            gsheet_push_sheets,
            gsheet_export_pdf,
            begin_local_pdf_export,
            cancel_local_pdf_export,
            export_local_pdf_sheets,
            finish_local_pdf_export,
            save_duplex_pdf,
            gsheet_save_copy,
            gsheet_list_comments,
            gsheet_add_comment,
            gsheet_reply_comment,
            gsheet_delete_comment,
            read_daily_report_log,
            write_daily_report_log,
            select_daily_report_log,
            import_daily_report_log,
        ])
        .run(tauri::generate_context!())
        .expect("Không khởi động được Đối chiếu Excel · PDF");
}
