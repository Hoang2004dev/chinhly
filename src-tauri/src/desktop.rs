use crate::google_auth::{AuthStatus, GoogleAuthManager};
use crate::google_sheets::GoogleSheetsApi;
use crate::gsheet_model::{CellUpdate, GSheetData, GSheetInfo, PollCell};
use crate::workbook_io::{self, digest, extension, MAX_BOOK};
use crate::recent_files::{DocumentKind as Kind, RecentStore};
use rfd::AsyncFileDialog;
use serde::Serialize;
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
    Manager, State, WebviewWindow,
};
use uuid::Uuid;

type Res<T> = Result<T, String>;
type Sessions<'a> = State<'a, Registry>;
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
#[derive(Serialize)]
struct Selected {
    id: String,
    name: String,
    size: u64,
}
#[derive(Serialize)]
struct Saved {
    name: String,
    backup: Option<String>,
}
#[derive(Default, Serialize)]
struct Restored {
    excel: Option<Selected>,
    pdf: Option<Selected>,
    warnings: Vec<String>,
}

fn label(path: &Path) -> String {
    path.file_name()
        .unwrap_or_default()
        .to_string_lossy()
        .into_owned()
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
        store.remember(kind, &doc.path).map_err(|e| format!("Không nhớ được tệp cho lần mở sau: {e}"))
    }).await
}
#[tauri::command]
async fn restore_documents(
    sessions: Sessions<'_>,
    recent: State<'_, Arc<RecentStore>>,
) -> Res<Restored> {
    let store = recent.inner().clone();
    let saved = blocking(move || store.read().map_err(|e| format!("Không đọc được danh sách tệp lần trước: {e}"))).await?;
    let mut result = Restored::default();
    for (kind, path) in [(Kind::Excel, saved.excel), (Kind::Pdf, saved.pdf)] {
        let Some(path) = path else { continue };
        let name = label(&path);
        match blocking(move || open(path, kind)).await.and_then(|doc| sessions.add(doc)) {
            Ok(file) => match kind {
                Kind::Excel => result.excel = Some(file),
                Kind::Pdf => result.pdf = Some(file),
            },
            Err(e) => result.warnings.push(format!("Không mở lại được {name}: {e}")),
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
fn google_save_oauth_config(
    raw_input: String,
    client_secret: Option<String>,
    auth: State<'_, Arc<GoogleAuthManager>>,
) -> Res<AuthStatus> {
    auth.save_config(&raw_input, client_secret.as_deref())
}

#[tauri::command]
async fn google_sign_in(auth: State<'_, Arc<GoogleAuthManager>>) -> Res<AuthStatus> {
    auth.sign_in().await
}

#[tauri::command]
fn google_sign_out(auth: State<'_, Arc<GoogleAuthManager>>) -> Res<AuthStatus> {
    auth.sign_out()
}

#[tauri::command]
async fn gsheet_open(
    url: String,
    api: State<'_, Arc<GoogleSheetsApi>>,
) -> Res<GSheetInfo> {
    api.open(&url).await
}

#[tauri::command]
async fn gsheet_read_sheet(
    spreadsheet_id: String,
    sheet_id: String,
    sheet_title: String,
    api: State<'_, Arc<GoogleSheetsApi>>,
) -> Res<GSheetData> {
    api.read_sheet(&spreadsheet_id, &sheet_id, &sheet_title).await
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
async fn gsheet_update_cells(
    spreadsheet_id: String,
    sheet_title: String,
    changes: Vec<CellUpdate>,
    api: State<'_, Arc<GoogleSheetsApi>>,
) -> Res<HashMap<String, PollCell>> {
    api.update_cells(&spreadsheet_id, &sheet_title, &changes).await
}

pub fn run() {
    tauri::Builder::default()
        .manage(Registry::default())
        .setup(|app| {
            let data_dir = app.path().app_data_dir()?;
            let path = data_dir.join("recent-documents.json");
            app.manage(Arc::new(RecentStore::new(path)));
            let auth = Arc::new(GoogleAuthManager::new(data_dir));
            let sheets_api = Arc::new(GoogleSheetsApi::new(auth.clone()));
            app.manage(auth);
            app.manage(sheets_api);
            Ok(())
        })
        .invoke_handler(tauri::generate_handler![
            select_excel,
            select_pdf,
            reopen_document,
            remember_document,
            restore_documents,
            read_excel,
            read_pdf_range,
            save_excel,
            close_document,
            google_auth_status,
            google_save_oauth_config,
            google_sign_in,
            google_sign_out,
            gsheet_open,
            gsheet_read_sheet,
            gsheet_poll_sheet,
            gsheet_update_cells,
        ])
        .run(tauri::generate_context!())
        .expect("Không khởi động được Đối chiếu Excel · PDF");
}
