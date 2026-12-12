//! Side-by-side staging, verification and atomic publication of an OOXML workbook.
use fs2::FileExt;
use quick_xml::{events::Event, Reader};
use sha2::{Digest, Sha256};
use std::{
    collections::{HashMap, HashSet},
    fs::{self, File, OpenOptions},
    io::{self, BufReader, Read, Write},
    path::{Path, PathBuf},
};
use tempfile::NamedTempFile;
use uuid::Uuid;
use zip::ZipArchive;

pub(crate) const MAX_BOOK: u64 = 256 * 1024 * 1024;
type Hash = [u8; 32];
type Res<T> = Result<T, String>;

fn err(e: impl std::fmt::Display) -> String {
    e.to_string()
}
fn hash_reader(mut reader: impl Read) -> Res<Hash> {
    let mut digest = Sha256::new();
    io::copy(&mut reader, &mut digest).map_err(err)?;
    Ok(digest.finalize().into())
}
pub(crate) fn digest(bytes: &[u8]) -> Hash {
    Sha256::digest(bytes).into()
}
fn hash_file(path: &Path) -> Res<Hash> {
    hash_reader(File::open(path).map_err(err)?)
}
fn existing_digest(path: &Path) -> Res<Option<Hash>> {
    match File::open(path) {
        Ok(f) => hash_reader(f).map(Some),
        Err(e) if e.kind() == io::ErrorKind::NotFound => Ok(None),
        Err(e) => Err(err(e)),
    }
}
fn unchanged(path: &Path, expected: Option<Hash>) -> Res<()> {
    if existing_digest(path)? != expected {
        return Err(format!(
            "File đã thay đổi bên ngoài: {}. Giữ cửa sổ mở để bảo toàn phần đang sửa.",
            path.display()
        ));
    }
    Ok(())
}

pub(crate) fn extension(path: &Path) -> String {
    path.extension()
        .and_then(|n| n.to_str())
        .unwrap_or("")
        .to_ascii_lowercase()
}
fn label(path: &Path) -> String {
    path.file_name()
        .map(|n| n.to_string_lossy().into_owned())
        .unwrap_or_default()
}
fn excel_owner(path: &Path) -> Res<()> {
    if path.with_file_name(format!("~${}", label(path))).exists() {
        Err(format!(
            "Excel đang giữ file {}. Đóng file trong Excel rồi lưu lại.",
            label(path)
        ))
    } else {
        Ok(())
    }
}
fn local_dir(path: &Path) -> Res<()> {
    match fs::create_dir(path) {
        Ok(()) => (),
        Err(e) if e.kind() == io::ErrorKind::AlreadyExists => (),
        Err(e) => return Err(err(e)),
    }
    let kind = fs::symlink_metadata(path).map_err(err)?.file_type();
    if kind.is_symlink() || !kind.is_dir() {
        return Err(format!("Thư mục không hợp lệ: {}", path.display()));
    }
    Ok(())
}
fn output_target(source: &Path, requested: &Path, copy: bool) -> Res<PathBuf> {
    let mut target = requested.to_path_buf();
    if target.extension().is_none() {
        target.set_extension(extension(source));
    }
    if extension(&target) != extension(source) {
        return Err("Bản sao phải cùng định dạng .xlsx hoặc .xlsm với file nguồn.".into());
    }
    let parent = target
        .parent()
        .ok_or("Chưa có thư mục đích.")?
        .canonicalize()
        .map_err(err)?;
    let target = parent.join(target.file_name().ok_or("Tên file trống.")?);
    if let Ok(m) = fs::symlink_metadata(&target) {
        if m.file_type().is_symlink() || !m.is_file() {
            return Err("Đích lưu phải là file thông thường.".into());
        }
        if m.permissions().readonly() {
            return Err("File đích đang ở chế độ chỉ đọc.".into());
        }
    }
    if copy
        && (source == target
            || target.exists() && same_file::is_same_file(source, &target).map_err(err)?)
    {
        return Err("Lưu bản sao cần một tên khác file đang mở.".into());
    }
    Ok(target)
}

fn verify_xml(input: impl Read) -> Res<()> {
    let mut parser = Reader::from_reader(BufReader::new(input));
    let mut buf = Vec::new();
    let (mut roots, mut depth) = (0usize, 0usize);
    loop {
        match parser.read_event_into(&mut buf).map_err(err)? {
            Event::Start(_) => {
                if depth == 0 {
                    roots += 1;
                }
                depth += 1;
            }
            Event::Empty(_) => {
                if depth == 0 {
                    roots += 1;
                }
            }
            Event::End(_) => depth = depth.checked_sub(1).ok_or("Thẻ XML đóng sai.")?,
            Event::DocType(_) => return Err("XML có DOCTYPE không được hỗ trợ.".into()),
            Event::Eof => break,
            _ => (),
        }
        buf.clear();
    }
    if roots != 1 || depth != 0 {
        Err("XML chưa đầy đủ.".into())
    } else {
        Ok(())
    }
}

fn sheet_links(book: &str, rels: &str, members: &HashSet<String>) -> Res<()> {
    let document = roxmltree::Document::parse(book).map_err(err)?;
    let relationships = roxmltree::Document::parse(rels).map_err(err)?;
    let targets: HashMap<_, _> = relationships
        .descendants()
        .filter(|n| n.has_tag_name("Relationship"))
        .filter(|n| n.attribute("TargetMode") != Some("External"))
        .filter_map(|n| Some((n.attribute("Id")?, n.attribute("Target")?)))
        .collect();
    let mut sheets = 0;
    for sheet in document
        .descendants()
        .filter(|n| n.has_tag_name("sheet") && n.parent().is_some_and(|p| p.has_tag_name("sheets")))
    {
        sheets += 1;
        let id = sheet
            .attributes()
            .find(|a| a.name() == "id")
            .ok_or("Sheet thiếu liên kết.")?
            .value();
        let target = targets.get(id).ok_or("Liên kết sheet không tồn tại.")?;
        let path = if target.starts_with('/') {
            target.trim_start_matches('/').to_owned()
        } else {
            format!("xl/{target}")
        };
        if !members.contains(&path) {
            return Err(format!("Thiếu thành phần sheet {path}."));
        }
    }
    if sheets == 0 {
        return Err("Workbook không có sheet.".into());
    }
    Ok(())
}

const VML: &str = "urn:schemas-microsoft-com:vml";
const XL: &str = "urn:schemas-microsoft-com:office:excel";
const OFFICE: &str = "urn:schemas-microsoft-com:office:office";

fn note_shapes<'a>(
    doc: &'a roxmltree::Document<'a>,
) -> Option<HashMap<&'a str, roxmltree::Node<'a, 'a>>> {
    let root = doc.root_element();
    if root.tag_name() != roxmltree::ExpandedName::from("xml") {
        return None;
    }
    let mut notes = HashMap::new();
    for node in root.children().filter(|n| n.is_element()) {
        if node.has_tag_name((VML, "shapetype")) || node.has_tag_name((OFFICE, "shapelayout")) {
            continue;
        }
        if !node.has_tag_name((VML, "shape")) {
            return None;
        }
        let mut clients = node
            .children()
            .filter(|n| n.has_tag_name((XL, "ClientData")));
        let client = clients.next()?;
        if client.attribute("ObjectType") != Some("Note") || clients.next().is_some() {
            return None;
        }
        for name in ["Row", "Column"] {
            let mut coords = client.children().filter(|n| n.has_tag_name((XL, name)));
            coords.next()?.text()?.trim().parse::<u32>().ok()?;
            if coords.next().is_some() {
                return None;
            }
        }
        if notes.insert(node.attribute("id")?, node).is_some() {
            return None;
        }
    }
    // Pictures, OLE, controls, external payloads and mixed drawings remain opaque.
    for n in root.descendants().filter(|n| n.is_element()) {
        let t = n.tag_name();
        let plain_note = match t.namespace() {
            Some(VML) => matches!(
                t.name(),
                "shapetype" | "stroke" | "path" | "shape" | "fill" | "shadow" | "textbox"
            ),
            Some(OFFICE) => matches!(t.name(), "shapelayout" | "idmap"),
            Some(XL) => matches!(
                t.name(),
                "ClientData"
                    | "MoveWithCells"
                    | "SizeWithCells"
                    | "Anchor"
                    | "AutoFill"
                    | "Row"
                    | "Column"
                    | "Visible"
            ),
            None => matches!(t.name(), "xml" | "div"),
            _ => false,
        };
        if !plain_note
            || n.attributes().any(|a| {
                matches!(a.name(), "href" | "src" | "relid")
                    || a.namespace()
                        .is_some_and(|ns| ns.ends_with("/relationships"))
            })
        {
            return None;
        }
    }
    Some(notes)
}

fn same_vml(a: roxmltree::Node, b: roxmltree::Node, depth: usize) -> bool {
    if depth > 128 || a.node_type() != b.node_type() || a.tag_name() != b.tag_name() {
        return false;
    }
    if !a.is_element() {
        return a.text() == b.text() && a.pi() == b.pi();
    }
    if a.attributes().len() != b.attributes().len()
        || !a.attributes().all(|attr| {
            b.attributes()
                .find(|b| b.name() == attr.name() && b.namespace() == attr.namespace())
                .map(|b| b.value())
                == Some(attr.value())
        })
    {
        return false;
    }
    if a.parent()
        .is_some_and(|p| p.has_tag_name((XL, "ClientData")))
        && (a.has_tag_name((XL, "Row")) || a.has_tag_name((XL, "Anchor")))
    {
        if [a, b].iter().any(|n| n.children().any(|c| !c.is_text())) {
            return false;
        }
        if a.has_tag_name((XL, "Row")) {
            return b
                .text()
                .is_some_and(|s| s.trim().parse::<u32>().is_ok_and(|r| r < 1048576));
        }
        let offsets = |n: roxmltree::Node| {
            n.text()?
                .split(',')
                .map(|v| v.trim().parse::<u32>().ok())
                .collect::<Option<Vec<_>>>()
        };
        let (Some(left), Some(right)) = (offsets(a), offsets(b)) else {
            return false;
        };
        return left.len() == 8
            && right.len() == 8
            && [0, 1, 4, 5].iter().all(|&i| left[i] == right[i])
            && right[2] < 1048576
            && right[6] < 1048576
            && right[3] < 65536
            && right[7] < 65536;
    }
    // Compare the root metadata separately from the shapes, which may be removed.
    let kept = |n: &roxmltree::Node| {
        !(depth == 0 && n.has_tag_name((VML, "shape")))
            && !(n.is_text() && n.text().unwrap_or("").trim().is_empty())
    };
    let mut x = a.children().filter(kept);
    let mut y = b.children().filter(kept);
    loop {
        match (x.next(), y.next()) {
            (Some(p), Some(q)) if same_vml(p, q, depth + 1) => {}
            (None, None) => return true,
            _ => return false,
        }
    }
}

fn verify_note_vml(original: &str, updated: Option<&str>) -> bool {
    let Ok(before) = roxmltree::Document::parse(original) else {
        return false;
    };
    let Some(old) = note_shapes(&before) else {
        return false;
    };
    if old.is_empty() {
        return false;
    }
    let Some(s) = updated else {
        return true;
    };
    let Ok(after) = roxmltree::Document::parse(s) else {
        return false;
    };
    let Some(notes) = note_shapes(&after) else {
        return false;
    };
    same_vml(before.root_element(), after.root_element(), 0)
        && notes
            .into_iter()
            .all(|(id, node)| old.get(id).is_some_and(|&src| same_vml(src, node, 1)))
}

fn verify_package(source: &Path, stage: &Path) -> Res<()> {
    let mut before = ZipArchive::new(File::open(source).map_err(err)?).map_err(err)?;
    let mut after = ZipArchive::new(File::open(stage).map_err(err)?).map_err(err)?;
    let mut members = HashSet::new();
    let mut expanded = 0u64;
    let (mut book, mut rels) = (String::new(), String::new());
    for i in 0..after.len() {
        let mut entry = after.by_index(i).map_err(err)?;
        let name = entry.name().to_owned();
        if entry.enclosed_name().is_none() || !members.insert(name.clone()) {
            return Err("Gói Excel chứa đường dẫn trùng hoặc không hợp lệ.".into());
        }
        expanded = expanded.saturating_add(entry.size());
        if expanded > 2_147_483_648 {
            return Err("Dữ liệu Excel giải nén vượt 2 GiB.".into());
        }
        match name.as_str() {
            "xl/workbook.xml" => {
                entry.read_to_string(&mut book).map_err(err)?;
            }
            "xl/_rels/workbook.xml.rels" => {
                entry.read_to_string(&mut rels).map_err(err)?;
            }
            _ if name.ends_with(".xml") || name.ends_with(".rels") => {
                verify_xml(&mut entry).map_err(|e| format!("{name}: {e}"))?;
            }
            _ => {
                io::copy(&mut entry, &mut io::sink()).map_err(err)?;
            }
        }
    }
    for name in [
        "[Content_Types].xml",
        "_rels/.rels",
        "xl/workbook.xml",
        "xl/_rels/workbook.xml.rels",
    ] {
        if !members.contains(name) {
            return Err(format!("Thiếu thành phần OOXML {name}."));
        }
    }
    sheet_links(&book, &rels, &members)?;
    for i in 0..before.len() {
        let entry = before.by_index(i).map_err(err)?;
        let name = entry.name().to_owned();
        if name.starts_with("_xmlsignatures/") {
            return Err("Workbook có chữ ký số. Việc sửa sẽ làm mất hiệu lực chữ ký.".into());
        }
        // Retain VBA, embedded OLE, drawings' images and other opaque contents verbatim.
        if !entry.is_dir() && !name.ends_with(".xml") && !name.ends_with(".rels") {
            let same = if members.contains(&name) {
                hash_reader(entry)? == hash_reader(after.by_name(&name).map_err(err)?)?
            } else {
                drop(entry);
                false
            };
            if !same {
                if name.starts_with("xl/drawings/") && name.ends_with(".vml") {
                    // A known worksheet note layer may change anchors or lose deleted notes.
                    // Everything else still requires byte-for-byte preservation.
                    fn read_layer(mut entry: impl Read) -> Res<String> {
                        let mut content = String::new();
                        entry
                            .by_ref()
                            .take(16 * 1024 * 1024 + 1)
                            .read_to_string(&mut content)
                            .map_err(err)?;
                        if content.len() > 16 * 1024 * 1024 {
                            return Err("Lớp ghi chú VML quá lớn.".into());
                        }
                        Ok(content)
                    }
                    let src = read_layer(before.by_index(i).map_err(err)?)?;
                    let updated = if members.contains(&name) {
                        Some(read_layer(after.by_name(&name).map_err(err)?)?)
                    } else {
                        None
                    };
                    if verify_note_vml(&src, updated.as_deref()) {
                        continue;
                    }
                }
                return Err(format!("Thành phần nhúng đã bị đổi hoặc bị thiếu: {name}."));
            }
        }
    }
    Ok(())
}

fn unique_name(path: &Path, marker: &str) -> String {
    format!(
        "{}__{}{}.{}",
        path.file_stem().unwrap_or_default().to_string_lossy(),
        marker,
        Uuid::new_v4(),
        extension(path)
    )
}
fn backup(target: &Path, expected: Hash) -> Res<PathBuf> {
    let dir = target
        .parent()
        .ok_or("Thiếu thư mục đích.")?
        .join(".doi_chieu_backup");
    local_dir(&dir)?;
    let mut partial = NamedTempFile::new_in(&dir).map_err(err)?;
    io::copy(&mut File::open(target).map_err(err)?, partial.as_file_mut()).map_err(err)?;
    partial.as_file().sync_all().map_err(err)?;
    if hash_file(partial.path())? != expected {
        return Err("Sao lưu không khớp với file cũ.".into());
    }
    let dest = dir.join(unique_name(target, ""));
    partial.persist_noclobber(&dest).map_err(err)?;
    sync_dir(&dir);
    Ok(dest)
}
fn sync_dir(dir: &Path) {
    #[cfg(unix)]
    {
        let _ = File::open(dir).and_then(|f| f.sync_all());
    }
    #[cfg(not(unix))]
    {
        let _ = dir;
    }
}
fn recover(staged: NamedTempFile, target: &Path, reason: String) -> String {
    let dir = target.parent().unwrap().join(".doi_chieu_recovery");
    let (file, pending) = match staged.keep() {
        Ok(value) => value,
        Err(e) => return format!("{reason}. Giữ ứng dụng mở để lưu lại. {e}"),
    };
    drop(file);
    let dest = dir.join(unique_name(target, "CHUA_THAY_THE_"));
    let saved = if local_dir(&dir).is_ok() && fs::rename(&pending, &dest).is_ok() {
        dest
    } else {
        pending
    };
    format!("{reason}. Bản đã kiểm tra được giữ tại {}", saved.display())
}

pub(crate) fn save(
    source: &Path,
    expected_source: Hash,
    requested: &Path,
    copy: bool,
    bytes: &[u8],
) -> Res<(String, Option<PathBuf>)> {
    save_with_options(source, expected_source, requested, copy, false, bytes)
}

struct LockGuard {
    file: Option<File>,
    path: PathBuf,
}

impl Drop for LockGuard {
    fn drop(&mut self) {
        self.file.take();
        let _ = fs::remove_file(&self.path);
    }
}

pub(crate) fn save_with_options(
    source: &Path,
    expected_source: Hash,
    requested: &Path,
    copy: bool,
    force_overwrite: bool,
    bytes: &[u8],
) -> Res<(String, Option<PathBuf>)> {
    let target = output_target(source, requested, copy)?;
    let dir = target.parent().unwrap();
    let lock_path = target.with_file_name(format!(".{}.doi_chieu.lock", label(&target)));
    let lock_file = OpenOptions::new()
        .read(true)
        .write(true)
        .create(true)
        .truncate(false)
        .open(&lock_path)
        .map_err(err)?;
    lock_file
        .try_lock_exclusive()
        .map_err(|_| "Một phiên khác đang lưu file này.".to_owned())?;
    let _lock_guard = LockGuard {
        file: Some(lock_file),
        path: lock_path,
    };

    let current_source_hash = if force_overwrite && !copy {
        hash_file(source)?
    } else {
        unchanged(source, Some(expected_source))?;
        expected_source
    };
    let previous = if copy {
        existing_digest(&target)?
    } else {
        Some(current_source_hash)
    };
    excel_owner(&target)?;
    let mut staged = tempfile::Builder::new()
        .prefix(".doi_chieu_")
        .suffix(&format!(".pending.{}", extension(&target)))
        .tempfile_in(dir)
        .map_err(err)?;
    staged.write_all(bytes).map_err(err)?;
    staged.as_file().sync_all().map_err(err)?;
    verify_package(source, staged.path())
        .map_err(|e| format!("Kiểm tra Excel trước khi lưu: {e}"))?;

    let prepare = || -> Res<Option<PathBuf>> {
        unchanged(source, Some(current_source_hash))?;
        unchanged(&target, previous)?;
        excel_owner(&target)?;
        let backup_path = if force_overwrite {
            previous.map(|h| backup(&target, h)).transpose()?
        } else {
            None
        };
        if previous.is_some() {
            fs::set_permissions(
                staged.path(),
                fs::metadata(&target).map_err(err)?.permissions(),
            )
            .map_err(err)?;
        }
        if copy {
            unchanged(source, Some(current_source_hash))?;
        }
        unchanged(&target, previous)?;
        excel_owner(&target)?;
        Ok(backup_path)
    };
    let backup_path = match prepare() {
        Ok(p) => p,
        Err(e) => return Err(recover(staged, &target, e)),
    };
    let mut pending_staged = staged;
    for attempt in 0..4 {
        let result = if previous.is_some() {
            pending_staged.persist(&target)
        } else {
            pending_staged.persist_noclobber(&target)
        };
        match result {
            Ok(_) => {
                sync_dir(dir);
                return Ok((label(&target), backup_path));
            }
            Err(e) => {
                let retryable = matches!(
                    e.error.kind(),
                    io::ErrorKind::PermissionDenied | io::ErrorKind::WouldBlock
                );
                if retryable && attempt < 3 {
                    pending_staged = e.file;
                    std::thread::sleep(std::time::Duration::from_millis(60));
                    continue;
                }
                return Err(recover(
                    e.file,
                    &target,
                    format!("Chưa thay được file đích: {}", e.error),
                ));
            }
        }
    }
    unreachable!()
}

#[cfg(test)]
#[path = "storage_tests.rs"]
mod tests;
