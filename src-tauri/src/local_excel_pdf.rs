#![cfg_attr(not(feature = "desktop"), allow(dead_code))]

use serde::Serialize;
use std::fs;
use std::io::{BufRead, BufReader};
use std::path::Path;
use std::process::{Command, Stdio};
use std::sync::atomic::{AtomicBool, AtomicUsize, Ordering};
use std::sync::{Arc, Mutex};

#[cfg(windows)]
use std::os::windows::process::CommandExt;

#[cfg(windows)]
const CREATE_NO_WINDOW: u32 = 0x0800_0000;

#[derive(Default)]
pub struct LocalExportControl {
    cancelled: AtomicBool,
    active_pids: Mutex<Vec<u32>>,
}

impl LocalExportControl {
    pub fn reset(&self) {
        self.cancelled.store(false, Ordering::SeqCst);
        if let Ok(mut guard) = self.active_pids.lock() {
            guard.clear();
        }
    }

    pub fn is_cancelled(&self) -> bool {
        self.cancelled.load(Ordering::SeqCst)
    }

    pub fn add_pid(&self, pid: u32) {
        if let Ok(mut guard) = self.active_pids.lock() {
            guard.push(pid);
        }
    }

    pub fn remove_pid(&self, pid: u32) {
        if let Ok(mut guard) = self.active_pids.lock() {
            guard.retain(|&p| p != pid);
        }
    }

    pub fn cancel(&self) {
        self.cancelled.store(true, Ordering::SeqCst);
        let pids: Vec<u32> = self
            .active_pids
            .lock()
            .map(|g| g.clone())
            .unwrap_or_default();
        for pid in pids {
            kill_process_tree(pid);
        }
    }
}

#[cfg(windows)]
fn kill_process_tree(pid: u32) {
    let _ = Command::new("taskkill")
        .args(["/PID", &pid.to_string(), "/T", "/F"])
        .creation_flags(CREATE_NO_WINDOW)
        .stdout(Stdio::null())
        .stderr(Stdio::null())
        .status();
}

#[cfg(not(windows))]
fn kill_process_tree(_pid: u32) {}

/// Chọn số tiến trình Excel song song hợp lý để tránh tốn thời gian khởi động Excel thừa khi ít sheet.
pub fn choose_worker_count(total_sheets: usize, requested: usize) -> usize {
    let cap = requested.clamp(1, 4);
    if total_sheets <= 5 || cap == 1 {
        return 1;
    }
    let ideal = (total_sheets + 4) / 5; // 6-10 -> 2, 11-15 -> 3, 16+ -> 4
    ideal.clamp(1, cap)
}

#[derive(Debug, Clone, Serialize, PartialEq, Eq)]
struct SheetJob {
    index: usize,
    name: String,
}

fn partition_jobs(sheet_names: &[String], workers: usize) -> Vec<Vec<SheetJob>> {
    let w = workers.max(1).min(sheet_names.len().max(1));
    let mut buckets: Vec<Vec<SheetJob>> = vec![Vec::new(); w];
    for (idx, name) in sheet_names.iter().enumerate() {
        buckets[idx % w].push(SheetJob {
            index: idx,
            name: name.clone(),
        });
    }
    buckets.into_iter().filter(|b| !b.is_empty()).collect()
}

/// Đóng gói danh sách file PDF thành 1 buffer nhị phân:
/// `[count: u32 LE]([len: u32 LE][bytes])...`
pub fn pack_pdf_parts(parts: &[Vec<u8>]) -> Result<Vec<u8>, String> {
    let count = u32::try_from(parts.len()).map_err(|_| "Quá nhiều sheet để đóng gói.".to_string())?;
    let total: usize = 4 + parts.iter().map(|p| 4 + p.len()).sum::<usize>();
    let mut out = Vec::with_capacity(total);
    out.extend_from_slice(&count.to_le_bytes());
    for (idx, bytes) in parts.iter().enumerate() {
        if !bytes.starts_with(b"%PDF") {
            return Err(format!("Sheet thứ {} không tạo ra PDF hợp lệ.", idx + 1));
        }
        let len = u32::try_from(bytes.len())
            .map_err(|_| format!("PDF của sheet thứ {} quá lớn.", idx + 1))?;
        out.extend_from_slice(&len.to_le_bytes());
        out.extend_from_slice(bytes);
    }
    Ok(out)
}

const EXCEL_COM_SCRIPT: &str = r#"param(
  [Parameter(Mandatory=$true)][string]$WorkbookPath,
  [Parameter(Mandatory=$true)][string]$SheetsJson,
  [Parameter(Mandatory=$true)][string]$OutDir
)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$rawJson = [System.IO.File]::ReadAllText($SheetsJson, [System.Text.Encoding]::UTF8)
$parsed = $rawJson | ConvertFrom-Json
if ($parsed -is [System.Array]) { $jobs = $parsed } else { $jobs = @($parsed) }

$excel = $null
$wb = $null
try {
  try {
    $excel = New-Object -ComObject Excel.Application
  } catch {
    Write-Output 'ERR:NO_EXCEL'
    exit 2
  }
  $excel.Visible = $false
  $excel.DisplayAlerts = $false
  $excel.ScreenUpdating = $false
  try { $excel.EnableEvents = $false } catch {}
  try { $excel.AskToUpdateLinks = $false } catch {}
  try { $excel.Interactive = $false } catch {}
  # Tắt giao tiếp máy in và tính toán lại công thức giúp thiết lập PageSetup nhanh gấp 10-20 lần.
  try { $excel.PrintCommunication = $false } catch {}
  try { $excel.Calculation = -4135 } catch {}

  # Mở bản sao tạm (UpdateLinks = 0, ReadOnly = $false để bật sheet ẩn & chỉnh PageSetup)
  $wb = $excel.Workbooks.Open($WorkbookPath, 0, $false)

  # Lượt 1: Thiết lập hàng loạt PageSetup khi PrintCommunication = $false (không gọi driver máy in từng thuộc tính).
  $sheets = @()
  for ($i = 0; $i -lt $jobs.Count; $i++) {
    $job = $jobs[$i]
    $name = [string]$job.name
    $ws = $null
    try {
      $ws = $wb.Worksheets.Item($name)
    } catch {
      Write-Output ("ERR:MISSING_SHEET:" + $name)
      exit 3
    }
    try {
      if ($ws.Visible -ne -1) { $ws.Visible = -1 }
    } catch {}
    try { $ws.DisplayPageBreaks = $false } catch {}

    # Cấu hình in 2 mặt: A4, khổ dọc, vừa chiều rộng, lề thường, không lưới/đầu-chân trang.
    $ps = $ws.PageSetup
    try { $ps.PaperSize = 9 } catch {}
    try { $ps.Orientation = 1 } catch {}
    try { $ps.Zoom = $false } catch {}
    try { $ps.FitToPagesWide = 1 } catch {}
    try { $ps.FitToPagesTall = $false } catch {}
    try { $ps.TopMargin = 54 } catch {}
    try { $ps.BottomMargin = 54 } catch {}
    try { $ps.LeftMargin = 50.4 } catch {}
    try { $ps.RightMargin = 50.4 } catch {}
    try { $ps.PrintGridlines = $false } catch {}
    try { $ps.LeftHeader = '' } catch {}
    try { $ps.CenterHeader = '' } catch {}
    try { $ps.RightHeader = '' } catch {}
    try { $ps.LeftFooter = '' } catch {}
    try { $ps.CenterFooter = '' } catch {}
    try { $ps.RightFooter = '' } catch {}

    $sheets += ,@($job, $ws)
  }

  # Cam kết toàn bộ PageSetup trong một lần duy nhất trước khi xuất PDF.
  try { $excel.PrintCommunication = $true } catch {}

  # Lượt 2: Xuất PDF từng sheet theo chỉ số gốc; tắt IncludeDocProperties để nhẹ và nhanh hơn.
  for ($i = 0; $i -lt $sheets.Count; $i++) {
    $job = $sheets[$i][0]
    $ws = $sheets[$i][1]
    $idx = [int]$job.index
    $outPdf = Join-Path $OutDir ("$idx.pdf")
    $ws.ExportAsFixedFormat(0, $outPdf, 0, $false, $false)
    Write-Output ("DONE:" + $idx)
    [Console]::Out.Flush()
  }
} finally {
  if ($null -ne $wb) {
    try { $wb.Close($false) } catch {}
    try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb) | Out-Null } catch {}
  }
  if ($null -ne $excel) {
    try { $excel.PrintCommunication = $true } catch {}
    try { $excel.Quit() } catch {}
    try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null } catch {}
  }
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
}
"#;

fn run_excel_worker(
    worker_id: usize,
    workbook_path: &Path,
    ext: &str,
    jobs: &[SheetJob],
    tmp_root: &Path,
    script_path: &Path,
    out_dir: &Path,
    control: &LocalExportControl,
    on_done: &(dyn Fn(usize) + Sync),
) -> Result<(), String> {
    if control.is_cancelled() {
        return Err("Đã dừng theo yêu cầu.".into());
    }

    let copy_path = tmp_root.join(format!("workbook_w{worker_id}.{ext}"));
    fs::copy(workbook_path, &copy_path)
        .map_err(|e| format!("Không sao chép được tệp Excel tạm để in: {e}"))?;

    let sheets_json = tmp_root.join(format!("sheets_w{worker_id}.json"));
    let json_bytes =
        serde_json::to_vec(jobs).map_err(|e| format!("Lỗi mã hóa danh sách sheet: {e}"))?;
    fs::write(&sheets_json, json_bytes)
        .map_err(|e| format!("Không ghi được danh sách sheet tạm: {e}"))?;

    let mut cmd = Command::new("powershell.exe");
    cmd.args([
        "-NoLogo",
        "-NoProfile",
        "-NonInteractive",
        "-ExecutionPolicy",
        "Bypass",
        "-WindowStyle",
        "Hidden",
        "-File",
    ])
    .arg(script_path)
    .arg("-WorkbookPath")
    .arg(&copy_path)
    .arg("-SheetsJson")
    .arg(&sheets_json)
    .arg("-OutDir")
    .arg(out_dir)
    .stdout(Stdio::piped())
    .stderr(Stdio::piped());

    #[cfg(windows)]
    cmd.creation_flags(CREATE_NO_WINDOW);

    let mut child = cmd
        .spawn()
        .map_err(|e| format!("Không khởi chạy được PowerShell để xuất PDF: {e}"))?;
    let pid = child.id();
    control.add_pid(pid);

    let mut special_error: Option<String> = None;
    if let Some(stdout) = child.stdout.take() {
        let reader = BufReader::new(stdout);
        for line in reader.lines().map_while(Result::ok) {
            let trimmed = line.trim();
            if let Some(rest) = trimmed.strip_prefix("DONE:") {
                if let Ok(idx) = rest.parse::<usize>() {
                    on_done(idx);
                }
            } else if trimmed == "ERR:NO_EXCEL" {
                special_error = Some(
                    "Máy tính chưa cài Microsoft Excel nên không thể xuất PDF từ tệp Excel cục bộ. Hãy cài Microsoft Excel hoặc mở bảng bằng “Mở Google Sheet…”.".into(),
                );
            } else if let Some(name) = trimmed.strip_prefix("ERR:MISSING_SHEET:") {
                special_error = Some(format!(
                    "Không tìm thấy sheet “{name}” trong tệp Excel. Hãy tải lại danh sách."
                ));
            }
        }
    }

    let output = child
        .wait_with_output()
        .map_err(|e| format!("Lỗi chờ tiến trình xuất PDF: {e}"))?;
    control.remove_pid(pid);

    if control.is_cancelled() {
        return Err("Đã dừng theo yêu cầu.".into());
    }
    if let Some(err) = special_error {
        return Err(err);
    }
    if !output.status.success() {
        let stderr = String::from_utf8_lossy(&output.stderr).trim().to_string();
        let detail = if stderr.is_empty() {
            format!("mã thoát {:?}", output.status.code())
        } else {
            stderr.lines().take(4).collect::<Vec<_>>().join(" ")
        };
        return Err(format!("Xuất PDF từ Excel thất bại: {detail}"));
    }
    Ok(())
}

/// Xuất từng sheet được chọn của workbook Excel cục bộ ra PDF theo thứ tự sheet.
/// Tự chia nhiều tiến trình Excel song song khi số sheet lớn và tắt PrintCommunication
/// khi thiết lập PageSetup để đạt tốc độ cao nhất.
pub fn export_workbook_sheets_pdf<F>(
    workbook_path: &Path,
    sheet_names: &[String],
    concurrency: usize,
    control: &LocalExportControl,
    on_done: F,
) -> Result<Vec<Vec<u8>>, String>
where
    F: Fn(usize, usize, &str) + Sync,
{
    if sheet_names.is_empty() {
        return Err("Chưa chọn sheet nào để xuất PDF.".into());
    }
    if !cfg!(windows) {
        return Err("Xuất PDF trực tiếp từ Excel cục bộ hiện chỉ hỗ trợ trên Windows.".into());
    }
    if control.is_cancelled() {
        return Err("Đã dừng theo yêu cầu.".into());
    }

    let tmp = tempfile::tempdir().map_err(|e| format!("Không tạo được thư mục tạm: {e}"))?;
    let ext = workbook_path
        .extension()
        .and_then(|s| s.to_str())
        .filter(|s| s.eq_ignore_ascii_case("xlsx") || s.eq_ignore_ascii_case("xlsm"))
        .unwrap_or("xlsx");

    let script_path = tmp.path().join("export.ps1");
    let mut script_with_bom = Vec::with_capacity(3 + EXCEL_COM_SCRIPT.len());
    script_with_bom.extend_from_slice(&[0xEF, 0xBB, 0xBF]);
    script_with_bom.extend_from_slice(EXCEL_COM_SCRIPT.as_bytes());
    fs::write(&script_path, script_with_bom)
        .map_err(|e| format!("Không tạo được script xuất PDF: {e}"))?;

    let out_dir = tmp.path().join("pdfs");
    fs::create_dir_all(&out_dir).map_err(|e| format!("Không tạo được thư mục xuất PDF: {e}"))?;

    let worker_count = choose_worker_count(sheet_names.len(), concurrency);
    let buckets = partition_jobs(sheet_names, worker_count);
    let done_count = Arc::new(AtomicUsize::new(0));
    let total = sheet_names.len();

    let first_err: Mutex<Option<String>> = Mutex::new(None);
    std::thread::scope(|s| {
        for (worker_id, jobs) in buckets.iter().enumerate() {
            let done_ref = Arc::clone(&done_count);
            let err_ref = &first_err;
            let on_done_ref = &on_done;
            let tmp_root = tmp.path();
            let script_ref = &script_path;
            let out_ref = &out_dir;
            s.spawn(move || {
                let res = run_excel_worker(
                    worker_id,
                    workbook_path,
                    ext,
                    jobs,
                    tmp_root,
                    script_ref,
                    out_ref,
                    control,
                    &|idx| {
                        let completed = done_ref.fetch_add(1, Ordering::SeqCst) + 1;
                        if let Some(name) = sheet_names.get(idx) {
                            on_done_ref(completed, total, name);
                        }
                    },
                );
                if let Err(e) = res {
                    let mut guard = err_ref.lock().unwrap();
                    if guard.is_none() {
                        *guard = Some(e);
                        // Dừng các worker khác sớm khi có lỗi nghiêm trọng.
                        control.cancel();
                    }
                }
            });
        }
    });

    if let Some(err) = first_err.into_inner().unwrap() {
        return Err(err);
    }
    if control.is_cancelled() {
        return Err("Đã dừng theo yêu cầu.".into());
    }

    let mut parts = Vec::with_capacity(sheet_names.len());
    for (idx, name) in sheet_names.iter().enumerate() {
        let pdf_path = out_dir.join(format!("{idx}.pdf"));
        let bytes = fs::read(&pdf_path).map_err(|_| {
            format!("Sheet “{name}” không tạo ra trang PDF (có thể sheet trống hoặc lỗi cấu hình trang in).")
        })?;
        if !bytes.starts_with(b"%PDF") {
            return Err(format!("Sheet “{name}” tạo ra tệp PDF không hợp lệ."));
        }
        parts.push(bytes);
    }
    Ok(parts)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn pack_pdf_parts_frames_lengths_and_rejects_invalid_headers() {
        let a = b"%PDF-1.7\nAAA".to_vec();
        let b = b"%PDF-1.7\nBBBBBB".to_vec();
        let packed = pack_pdf_parts(&[a.clone(), b.clone()]).expect("pack succeeds");
        assert_eq!(u32::from_le_bytes(packed[0..4].try_into().unwrap()), 2);
        let len0 = u32::from_le_bytes(packed[4..8].try_into().unwrap()) as usize;
        assert_eq!(len0, a.len());
        assert_eq!(&packed[8..8 + len0], a.as_slice());
        let off1 = 8 + len0;
        let len1 = u32::from_le_bytes(packed[off1..off1 + 4].try_into().unwrap()) as usize;
        assert_eq!(len1, b.len());
        assert_eq!(&packed[off1 + 4..off1 + 4 + len1], b.as_slice());

        let err = pack_pdf_parts(&[b"NOT_A_PDF".to_vec()]).unwrap_err();
        assert!(err.contains("không tạo ra PDF hợp lệ"));
    }

    #[test]
    fn worker_scaling_and_partitioning_preserve_all_indices() {
        assert_eq!(choose_worker_count(1, 4), 1);
        assert_eq!(choose_worker_count(5, 4), 1);
        assert_eq!(choose_worker_count(6, 4), 2);
        assert_eq!(choose_worker_count(12, 4), 3);
        assert_eq!(choose_worker_count(20, 4), 4);
        assert_eq!(choose_worker_count(20, 2), 2);
        assert_eq!(choose_worker_count(20, 1), 1);

        let names: Vec<String> = (1..=7).map(|i| format!("1-0{i}")).collect();
        let buckets = partition_jobs(&names, 3);
        assert_eq!(buckets.len(), 3);
        let mut flat: Vec<SheetJob> = buckets.into_iter().flatten().collect();
        flat.sort_by_key(|j| j.index);
        assert_eq!(flat.len(), 7);
        for (i, job) in flat.iter().enumerate() {
            assert_eq!(job.index, i);
            assert_eq!(job.name, names[i]);
        }
    }
}
