#![cfg_attr(not(feature = "desktop"), allow(dead_code))]

use serde::Serialize;
use std::fs;
use std::io::{BufRead, BufReader};
use std::path::{Path, PathBuf};
use std::process::{Command, Stdio};
use std::sync::atomic::{AtomicBool, AtomicUsize, Ordering};
use std::sync::{Arc, Mutex};
use std::time::{Duration, Instant};

#[cfg(windows)]
use std::os::windows::process::CommandExt;

#[cfg(windows)]
const CREATE_NO_WINDOW: u32 = 0x0800_0000;

/// Thời gian chờ script tự đóng Excel trước khi buộc dừng tiến trình PowerShell.
const STOP_GRACE: Duration = Duration::from_secs(20);

#[derive(Default)]
pub struct LocalExportControl {
    cancelled: AtomicBool,
    active_pids: Arc<Mutex<Vec<u32>>>,
    /// Script kiểm tra tệp này giữa các bước để tự dừng và đóng Excel.
    stop_file: Mutex<Option<PathBuf>>,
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

    /// Phải gọi trước khi kiểm tra `is_cancelled`, để lệnh dừng đến lúc nào cũng tạo được tệp báo dừng.
    fn set_stop_file(&self, path: Option<PathBuf>) {
        if let Ok(mut guard) = self.stop_file.lock() {
            *guard = path;
        }
    }

    /// Yêu cầu dừng và trả về ngay. Excel do COM khởi chạy không phải tiến trình con của PowerShell,
    /// nên giết PowerShell sẽ bỏ lại EXCEL.EXE chạy ẩn; vì vậy để script tự đóng Excel trước.
    pub fn cancel(&self) {
        self.cancelled.store(true, Ordering::SeqCst);
        if let Ok(guard) = self.stop_file.lock() {
            if let Some(path) = guard.as_ref() {
                let _ = fs::write(path, b"stop");
            }
        }
        let pids: Vec<u32> = self
            .active_pids
            .lock()
            .map(|g| g.clone())
            .unwrap_or_default();
        if pids.is_empty() {
            return;
        }
        let active = Arc::clone(&self.active_pids);
        std::thread::spawn(move || {
            let running = || -> Vec<u32> {
                active
                    .lock()
                    .map(|g| pids.iter().copied().filter(|p| g.contains(p)).collect())
                    .unwrap_or_default()
            };
            let deadline = Instant::now() + STOP_GRACE;
            while !running().is_empty() && Instant::now() < deadline {
                std::thread::sleep(Duration::from_millis(200));
            }
            for pid in running() {
                kill_process_tree(pid);
            }
        });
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
  [Parameter(Mandatory=$true)][string]$OutDir,
  [Parameter(Mandatory=$true)][string]$StopFile
)
$ErrorActionPreference = 'Stop'
# `exit` trong khối try vẫn chạy finally, nên Excel luôn được đóng khi người dùng bấm Dừng.
function Stop-IfRequested { if ([System.IO.File]::Exists($StopFile)) { exit 4 } }
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$rawJson = [System.IO.File]::ReadAllText($SheetsJson, [System.Text.Encoding]::UTF8)
$parsed = $rawJson | ConvertFrom-Json
if ($parsed -is [System.Array]) { $jobs = $parsed } else { $jobs = @($parsed) }

function Set-ColWidthPt($colObj, [double]$targetPt) {
  for ($k = 0; $k -lt 6; $k++) {
    $curPt = [double]$colObj.Width
    if ($curPt -le 0 -or [math]::Abs($curPt - $targetPt) -lt 0.5) { break }
    $delta = ($targetPt - $curPt) / 5.25
    $nextW = [math]::Max(0.5, [math]::Min(255.0, [double]$colObj.ColumnWidth + $delta))
    if ([math]::Abs($nextW - [double]$colObj.ColumnWidth) -lt 0.01) { break }
    $colObj.ColumnWidth = $nextW
  }
}

$excel = $null
$wb = $null
try {
  Stop-IfRequested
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

  # Ưu tiên dùng máy in ảo nội bộ "Microsoft Print to PDF" (chỉ trong tiến trình Excel này, không đổi máy in mặc định Windows)
  # để luôn hỗ trợ khổ A4 (PaperSize=9) và tránh lỗi 0x800A03EC / treo mạng do máy in vật lý đang tắt.
  try {
    $pdfDev = (Get-ItemProperty 'HKCU:\Software\Microsoft\Windows NT\CurrentVersion\Devices' -ErrorAction SilentlyContinue).'Microsoft Print to PDF'
    if ($pdfDev) {
      $pdfPort = ($pdfDev -split ',')[-1].Trim()
      if ($pdfPort) { $excel.ActivePrinter = "Microsoft Print to PDF on $pdfPort" }
    }
  } catch {}

  # Mở bản sao tạm (UpdateLinks = 0, ReadOnly = $false để bật sheet ẩn & chỉnh PageSetup)
  Stop-IfRequested
  $wb = $excel.Workbooks.Open($WorkbookPath, 0, $false)

  # Nhận diện file tải từ Google Sheets (Normal = Arial 10) để bù độ rộng cột sang chuẩn MDW=7 của Excel.
  $isGsheetXlsx = $false
  try {
    $normalFont = $wb.Styles.Item('Normal').Font
    if ($normalFont.Name -eq 'Arial' -and [math]::Abs([double]$normalFont.Size - 10.0) -lt 0.01) {
      $isGsheetXlsx = $true
    }
  } catch {}

  # Tắt tính toán lại công thức & giao tiếp máy in SAU khi mở workbook để PageSetup áp dụng chính xác và nhanh.
  try { $excel.Calculation = -4135 } catch {}
  try { $excel.PrintCommunication = $false } catch {}

  # Lượt 1: Xóa ngắt trang thủ công, xóa PrintArea cũ và thiết lập hàng loạt PageSetup.
  $sheets = New-Object System.Collections.ArrayList
  for ($i = 0; $i -lt $jobs.Count; $i++) {
    Stop-IfRequested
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
    try { $ws.ResetAllPageBreaks() } catch {}

    # Xác định vùng dữ liệu thực sự có nội dung (bỏ qua cột/hàng trống định dạng thừa như cột H..Y từ Google Sheets)
    # để FitToPagesWide=1 không bóp nhỏ bảng sang 1/3 bên trái trang A4.
    $printRange = $null
    $printAreaAddr = ''
    try {
      $origin = $ws.Cells.Item(1, 1)
      # LookIn = xlFormulas (-4123): tìm cả ô nằm trong hàng/cột đang ẩn (xlValues bỏ qua ô ẩn).
      $lastRowCell = $ws.Cells.Find('*', $origin, -4123, 2, 1, 2)
      $lastColCell = $ws.Cells.Find('*', $origin, -4123, 2, 2, 2)
      if ($null -ne $lastRowCell -and $null -ne $lastColCell) {
        $lastRow = [int]$lastRowCell.Row
        $lastCol = [int]$lastColCell.Column
        try {
          if ($lastRowCell.MergeCells) {
            $ma = $lastRowCell.MergeArea
            $lastRow = [math]::Max($lastRow, [int]$ma.Row + [int]$ma.Rows.Count - 1)
          }
        } catch {}
        try {
          if ($lastColCell.MergeCells) {
            $ma = $lastColCell.MergeArea
            $lastCol = [math]::Max($lastCol, [int]$ma.Column + [int]$ma.Columns.Count - 1)
          }
        } catch {}
        $headerCheckRows = [math]::Min(5, $lastRow)
        for ($hr = 1; $hr -le $headerCheckRows; $hr++) {
          try {
            $hc = $ws.Cells.Item($hr, 1)
            if ($hc.MergeCells) {
              $ma = $hc.MergeArea
              $lastCol = [math]::Max($lastCol, [int]$ma.Column + [int]$ma.Columns.Count - 1)
            }
          } catch {}
        }
        $printRange = $ws.Range($origin, $ws.Cells.Item($lastRow, $lastCol))
        $printAreaAddr = [string]$printRange.Address($true, $true, 1)
      }
    } catch {}
    # KHÔNG dùng `$x = if (...) { $range }`: PowerShell sẽ liệt kê (unroll) đối tượng Range thành mảng từng ô,
    # khiến .Column/.Rows/.SpecialCells chạy trên từng ô (sai kết quả và rất chậm).
    $targetRange = $printRange
    if ($null -eq $targetRange) { $targetRange = $ws.UsedRange }
    $firstRow = [int]$targetRange.Row
    $rowCount = [int]$targetRange.Rows.Count
    $firstCol = [int]$targetRange.Column
    $colCount = [int]$targetRange.Columns.Count

    # Ghi nhận hàng ẩn và chiều cao gốc của các hàng hiển thị trước khi đổi độ rộng cột.
    # Chỉ giữ chiều cao đặt tay khi nó CAO HƠN nhu cầu thực tế (như hàng trống/chữ ký);
    # hàng đặt tay thấp hơn nội dung sẽ luôn được mở rộng để viền bảng không bao giờ che chữ.
    $visibleRows = New-Object System.Collections.ArrayList
    $hiddenRows = New-Object System.Collections.ArrayList
    $origHeights = @{}
    for ($r = $firstRow; $r -lt ($firstRow + $rowCount); $r++) {
      try {
        $rowObj = $ws.Rows.Item($r)
        if ($rowObj.Hidden -eq $true) {
          [void]$hiddenRows.Add($r)
          continue
        }
        $rh = [double]$rowObj.RowHeight
        if ($rh -le 0) { continue }
        [void]$visibleRows.Add($r)
        $origHeights[$r] = $rh
      } catch {}
    }

    $manualMinHeights = @{}
    try { $targetRange.Rows.AutoFit() | Out-Null } catch {}
    foreach ($r in $hiddenRows) {
      try { $ws.Rows.Item($r).Hidden = $true } catch {}
    }
    foreach ($r in $visibleRows) {
      try {
        $fittedBefore = [double]$ws.Rows.Item($r).RowHeight
        $origH = [double]$origHeights[$r]
        if ($origH -gt 16.5 -and $origH -gt ($fittedBefore + 0.5)) {
          $manualMinHeights[$r] = $origH
        }
      } catch {}
    }

    if ($isGsheetXlsx) {
      for ($c = $firstCol; $c -lt ($firstCol + $colCount); $c++) {
        try {
          $colObj = $ws.Columns.Item($c)
          if ($colObj.Hidden -eq $true) { continue }
          $cw = [double]$colObj.ColumnWidth
          if ($cw -le 0) { continue }
          # Excel COM trả về ColumnWidth đã trừ ~0.71 ký tự lề so với thuộc tính width trong XML.
          # Google Sheets: px = width * 8 (MDW=8). Đặt độ rộng theo point (px * 0.75) để không phụ thuộc
          # MDW/DPI của Excel trên từng máy; lặp tối đa 4 lần vì Excel làm tròn theo lưới pixel.
          $gsPx = [math]::Round(($cw + 0.71) * 8.0)
          $targetPt = $gsPx * 0.75
          for ($k = 0; $k -lt 4; $k++) {
            $curPt = [double]$colObj.Width
            if ($curPt -le 0 -or $curPt -ge ($targetPt - 0.4)) { break }
            $colObj.ColumnWidth = [math]::Min(255.0, [double]$colObj.ColumnWidth + ($targetPt - $curPt) / 5.25)
          }
        } catch {}
      }
    }

    # Bật tự ngắt dòng cho ô chữ nằm trong bảng có kẻ viền nhưng đang tắt WrapText để tránh bị ô/viền bên cạnh
    # che mất chữ. Chạy TRƯỚC khi tắt WrapText ở ô số để bảng đã định dạng chuẩn thoát ngay sau 1 lần kiểm tra.
    try {
      if ($targetRange.WrapText -ne $true) {
        $lastC = $firstCol + $colCount - 1
        foreach ($r in $visibleRows) {
          try {
            $rowSpan = $ws.Range($ws.Cells.Item($r, $firstCol), $ws.Cells.Item($r, $lastC))
            if ($rowSpan.WrapText -eq $true) { continue }
            for ($c = $firstCol; $c -le $lastC; $c++) {
              $cell = $ws.Cells.Item($r, $c)
              if ($cell.WrapText -eq $true -or $cell.ShrinkToFit -eq $true) { continue }
              $val = $cell.Value2
              if ($null -eq $val -or ($val -isnot [string]) -or $val.Trim().Length -eq 0) { continue }
              $hasBorder = $false
              try {
                if ([int]$cell.Borders.Item(7).LineStyle -ne -4142 -or [int]$cell.Borders.Item(10).LineStyle -ne -4142 -or [int]$cell.Borders.Item(9).LineStyle -ne -4142) {
                  $hasBorder = $true
                }
              } catch {}
              if ($hasBorder -or $cell.MergeCells -eq $true) {
                $cell.WrapText = $true
              }
            }
          } catch {}
        }
      }
    } catch {}

    # Ô số/ngày không bao giờ xuống dòng: tắt ngắt dòng và bật "thu nhỏ cho vừa ô" để khi in thu nhỏ vừa trang
    # không bị hiện ######## mà vẫn giữ nguyên độ rộng cột (bố cục giống Google Sheets/Excel).
    # SpecialCells: 2 = hằng số, -4123 = công thức; 1 = kiểu số (gồm cả ngày tháng).
    if (($rowCount * $colCount) -gt 1) {
      foreach ($cellType in @(2, -4123)) {
        try {
          $numCells = $targetRange.SpecialCells($cellType, 1)
          if ($null -ne $numCells) {
            $numCells.WrapText = $false
            $numCells.ShrinkToFit = $true
          }
        } catch {}
      }
    }

    # Hai lượt AutoFit khắc phục lệch độ rộng/chiều cao phông giữa màn hình (GDI 100%) và bản in PDF (FitToPagesWide):
    # - Lượt A: AutoFit theo độ rộng cột thật.
    # - Lượt B: Thu hẹp tạm cột 6% rồi AutoFit để phát hiện ô sát mép sẽ xuống thêm dòng khi xuất PDF, sau đó trả lại độ rộng thật.
    # Cuối cùng cộng đệm trên/dưới theo chiều cao (không bị giới hạn cứng 6pt) và giữ chiều cao đặt tay nếu cao hơn.
    $normalHeights = @{}
    try { $targetRange.Rows.AutoFit() | Out-Null } catch {}
    foreach ($r in $hiddenRows) {
      try { $ws.Rows.Item($r).Hidden = $true } catch {}
    }
    foreach ($r in $visibleRows) {
      try { $normalHeights[$r] = [double]$ws.Rows.Item($r).RowHeight } catch {}
    }

    $savedCols = @{}
    for ($c = $firstCol; $c -lt ($firstCol + $colCount); $c++) {
      try {
        $colObj = $ws.Columns.Item($c)
        if ($colObj.Hidden -eq $true) { continue }
        $cw = [double]$colObj.ColumnWidth
        if ($cw -gt 0.6) {
          $savedCols[$c] = $cw
          $colObj.ColumnWidth = [math]::Max(0.5, [math]::Round($cw * 0.94, 2))
        }
      } catch {}
    }

    $narrowHeights = @{}
    if ($savedCols.Count -gt 0) {
      try { $targetRange.Rows.AutoFit() | Out-Null } catch {}
      foreach ($r in $hiddenRows) {
        try { $ws.Rows.Item($r).Hidden = $true } catch {}
      }
      foreach ($r in $visibleRows) {
        try { $narrowHeights[$r] = [double]$ws.Rows.Item($r).RowHeight } catch {}
      }
      foreach ($c in $savedCols.Keys) {
        try { $ws.Columns.Item([int]$c).ColumnWidth = [double]$savedCols[$c] } catch {}
      }
    }

    foreach ($r in $visibleRows) {
      try {
        $normH = [double]$normalHeights[$r]
        $narH = if ($narrowHeights.ContainsKey($r)) { [double]$narrowHeights[$r] } else { $normH }
        if ($narH -gt ($normH + 2.0)) {
          $safeH = $narH + [math]::Max(4.0, [math]::Round($narH * 0.04, 2))
        } else {
          $safeH = $normH + [math]::Max(4.0, [math]::Round($normH * 0.08, 2))
        }
        if ($manualMinHeights.ContainsKey($r)) {
          $safeH = [math]::Max([double]$manualMinHeights[$r], $safeH)
        }
        $ws.Rows.Item($r).RowHeight = [math]::Min(409.0, $safeH)
      } catch {}
    }

    # Excel AutoFit bỏ qua ô gộp (như tiêu đề A1:G1, A2:G2, A3:G3 hoặc ô gộp trong bảng):
    # đo chiều cao thật bằng 1 ô nháp ngoài PrintArea có đúng độ rộng tổng (nhân 0.94 dự phòng bản in) và đúng phông.
    try {
      if ($targetRange.MergeCells -ne $false) {
        $lastC = $firstCol + $colCount - 1
        $scratchCol = [math]::Min(16380, $lastC + 5)
        $scratchRow = [math]::Min(1048570, $firstRow + $rowCount + 5)
        $scratchColObj = $ws.Columns.Item($scratchCol)
        $scratchRowObj = $ws.Rows.Item($scratchRow)
        $scratchCell = $ws.Cells.Item($scratchRow, $scratchCol)
        $seenMerges = @{}
        foreach ($r in $visibleRows) {
          try {
            $rowSpan = $ws.Range($ws.Cells.Item($r, $firstCol), $ws.Cells.Item($r, $lastC))
            if ($rowSpan.MergeCells -eq $false) { continue }
            for ($c = $firstCol; $c -le $lastC; $c++) {
              $cell = $ws.Cells.Item($r, $c)
              if ($cell.MergeCells -ne $true) { continue }
              $ma = $cell.MergeArea
              $addr = [string]$ma.Address($true, $true, 1)
              if ($seenMerges.ContainsKey($addr)) { continue }
              $seenMerges[$addr] = $true
              $topLeft = $ma.Cells.Item(1, 1)
              if ($topLeft.ShrinkToFit -eq $true) { continue }
              $rawVal = $topLeft.Value2
              $txt = if ($rawVal -is [string]) { $rawVal } else { [string]$topLeft.Text }
              if ([string]::IsNullOrWhiteSpace($txt)) { continue }
              if ($topLeft.WrapText -ne $true) {
                try { $topLeft.WrapText = $true } catch {}
              }
              $spanPt = 0.0
              $mcStart = [int]$ma.Column
              $mcEnd = $mcStart + [int]$ma.Columns.Count - 1
              for ($mc = $mcStart; $mc -le $mcEnd; $mc++) {
                $colM = $ws.Columns.Item($mc)
                if ($colM.Hidden -ne $true) { $spanPt += [double]$colM.Width }
              }
              if ($spanPt -le 0) { continue }
              Set-ColWidthPt $scratchColObj ([math]::Max(12.0, $spanPt * 0.94))
              $scratchCell.Clear() | Out-Null
              $scratchCell.NumberFormat = '@'
              $scratchCell.Value2 = $txt
              try { $scratchCell.Font.Name = $topLeft.Font.Name } catch {}
              try { $scratchCell.Font.Size = $topLeft.Font.Size } catch {}
              try { $scratchCell.Font.Bold = $topLeft.Font.Bold } catch {}
              try { $scratchCell.Font.Italic = $topLeft.Font.Italic } catch {}
              $scratchCell.WrapText = $true
              $scratchRowObj.AutoFit() | Out-Null
              $mergedH = [double]$scratchRowObj.RowHeight
              $mergedNeeded = $mergedH + [math]::Max(4.0, [math]::Round($mergedH * 0.06, 2))
              $mrStart = [int]$ma.Row
              $mrEnd = $mrStart + [int]$ma.Rows.Count - 1
              if ($mrStart -eq $mrEnd) {
                $curH = [double]$ws.Rows.Item($mrStart).RowHeight
                if ($mergedNeeded -gt $curH) {
                  $ws.Rows.Item($mrStart).RowHeight = [math]::Min(409.0, $mergedNeeded)
                }
              } else {
                $curTotal = 0.0
                $lastVisMr = -1
                for ($mr = $mrStart; $mr -le $mrEnd; $mr++) {
                  $mrObj = $ws.Rows.Item($mr)
                  if ($mrObj.Hidden -ne $true) {
                    $curTotal += [double]$mrObj.RowHeight
                    $lastVisMr = $mr
                  }
                }
                if ($lastVisMr -gt 0 -and $mergedNeeded -gt $curTotal) {
                  $deficit = $mergedNeeded - $curTotal
                  $lastMrObj = $ws.Rows.Item($lastVisMr)
                  $lastMrObj.RowHeight = [math]::Min(409.0, [double]$lastMrObj.RowHeight + $deficit)
                }
              }
              $scratchCell.Clear() | Out-Null
            }
          } catch {}
        }
        try { $scratchRowObj.Clear() | Out-Null } catch {}
        try { $scratchColObj.ColumnWidth = $ws.StandardWidth } catch {}
      }
    } catch {}

    # Cấu hình in 2 mặt: A4, khổ dọc, vừa chiều rộng (1 trang ngang, tự động trang dọc), lề trên/trái/phải 1 cm (28.35pt), dưới 0.5 cm (14.17pt), không lưới/đầu-chân trang.
    $ps = $ws.PageSetup
    try { $ps.PrintArea = $printAreaAddr } catch {}
    try { $ps.PrintTitleRows = '' } catch {}
    try { $ps.PrintTitleColumns = '' } catch {}
    try { $ps.PaperSize = 9 } catch {}
    try { $ps.Orientation = 1 } catch {}
    try { $ps.Order = 1 } catch {}
    try { $ps.Zoom = $false } catch {}
    try { $ps.FitToPagesWide = 1 } catch {}
    try { $ps.FitToPagesTall = $false } catch {}
    try { $ps.TopMargin = 28.35 } catch {}
    try { $ps.BottomMargin = 14.17 } catch {}
    try { $ps.LeftMargin = 28.35 } catch {}
    try { $ps.RightMargin = 28.35 } catch {}
    try { $ps.HeaderMargin = 0 } catch {}
    try { $ps.FooterMargin = 0 } catch {}
    try { $ps.CenterHorizontally = $true } catch {}
    try { $ps.CenterVertically = $false } catch {}
    try { $ps.PrintGridlines = $false } catch {}
    try { $ps.LeftHeader = '' } catch {}
    try { $ps.CenterHeader = '' } catch {}
    try { $ps.RightHeader = '' } catch {}
    try { $ps.LeftFooter = '' } catch {}
    try { $ps.CenterFooter = '' } catch {}
    try { $ps.RightFooter = '' } catch {}

    [void]$sheets.Add(@($job, $ws, $printAreaAddr))
  }

  # Cam kết toàn bộ PageSetup trong một lần duy nhất trước khi xuất PDF.
  try { $excel.PrintCommunication = $true } catch {}

  # Lượt 2: Kiểm tra chắc chắn A4, Zoom=False, FitToPagesWide=1 và PrintArea đã có hiệu lực rồi xuất PDF.
  for ($i = 0; $i -lt $sheets.Count; $i++) {
    Stop-IfRequested
    $pair = $sheets[$i]
    $job = $pair[0]
    $ws = $pair[1]
    $printAreaAddr = [string]$pair[2]
    $ps = $ws.PageSetup
    try {
      if ($ps.PaperSize -ne 9 -or $ps.Orientation -ne 1 -or $ps.Zoom -ne $false -or $ps.FitToPagesWide -ne 1) {
        try { $ps.PaperSize = 9 } catch {}
        try { $ps.Orientation = 1 } catch {}
        try { $ps.Zoom = $false } catch {}
        try { $ps.FitToPagesWide = 1 } catch {}
        try { $ps.FitToPagesTall = $false } catch {}
      }
      if ($printAreaAddr -and $ps.PrintArea -ne $printAreaAddr) {
        try { $ps.PrintArea = $printAreaAddr } catch {}
      }
    } catch {}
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
    stop_file: &Path,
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
    .arg("-StopFile")
    .arg(stop_file)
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

    let waited = child.wait_with_output();
    control.remove_pid(pid);
    let output = waited.map_err(|e| format!("Lỗi chờ tiến trình xuất PDF: {e}"))?;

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
    let tmp = tempfile::tempdir().map_err(|e| format!("Không tạo được thư mục tạm: {e}"))?;
    let stop_file = tmp.path().join("stop");
    control.set_stop_file(Some(stop_file.clone()));
    if control.is_cancelled() {
        return Err("Đã dừng theo yêu cầu.".into());
    }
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
            let stop_ref = &stop_file;
            s.spawn(move || {
                let res = run_excel_worker(
                    worker_id,
                    workbook_path,
                    ext,
                    jobs,
                    tmp_root,
                    script_ref,
                    out_ref,
                    stop_ref,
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

    control.set_stop_file(None);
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
    fn cancel_signals_the_script_instead_of_orphaning_excel() {
        let dir = tempfile::tempdir().unwrap();
        let stop = dir.path().join("stop");
        let control = LocalExportControl::default();
        control.set_stop_file(Some(stop.clone()));
        assert!(!stop.exists());
        control.cancel();
        assert!(control.is_cancelled());
        assert!(stop.exists());
        control.reset();
        assert!(!control.is_cancelled());
        // Kiểm tra dừng: trước khi mở Excel, trước khi mở tệp và trước từng sheet ở cả hai lượt.
        assert_eq!(EXCEL_COM_SCRIPT.matches("\n  Stop-IfRequested").count(), 2);
        assert_eq!(EXCEL_COM_SCRIPT.matches("\n    Stop-IfRequested").count(), 2);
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

    #[test]
    fn excel_com_script_rescales_gsheet_widths_and_centers_horizontally() {
        assert!(EXCEL_COM_SCRIPT.contains("$isGsheetXlsx"));
        assert!(EXCEL_COM_SCRIPT.contains("$gsPx = [math]::Round(($cw + 0.71) * 8.0)"));
        assert!(EXCEL_COM_SCRIPT.contains("$targetPt = $gsPx * 0.75"));
        assert!(EXCEL_COM_SCRIPT.contains("$ps.CenterHorizontally = $true"));
        assert!(EXCEL_COM_SCRIPT.contains("$ps.TopMargin = 28.35"));
        assert!(EXCEL_COM_SCRIPT.contains("$ps.BottomMargin = 14.17"));
        assert!(EXCEL_COM_SCRIPT.contains("$ps.LeftMargin = 28.35"));
        assert!(EXCEL_COM_SCRIPT.contains("$ps.RightMargin = 28.35"));
        assert!(EXCEL_COM_SCRIPT.contains("if ($origH -gt 16.5 -and $origH -gt ($fittedBefore + 0.5))"));
        assert!(EXCEL_COM_SCRIPT.contains("[math]::Round($cw * 0.94, 2)"));
        assert!(EXCEL_COM_SCRIPT.contains("$scratchCell.NumberFormat = '@'"));
        assert!(EXCEL_COM_SCRIPT.contains("Set-ColWidthPt $scratchColObj"));
        assert!(EXCEL_COM_SCRIPT.contains("if ($hasBorder -or $cell.MergeCells -eq $true)"));
        // Bật WrapText ô chữ trong bảng phải chạy trước khi tắt WrapText ở ô số.
        let wrap_idx = EXCEL_COM_SCRIPT.find("$cell.WrapText = $true").unwrap();
        let num_idx = EXCEL_COM_SCRIPT.find("$numCells.ShrinkToFit = $true").unwrap();
        assert!(wrap_idx < num_idx);
        // Range không được gán qua biểu thức if (PowerShell sẽ unroll thành mảng từng ô).
        assert!(!EXCEL_COM_SCRIPT.contains("$targetRange = if"));
        assert!(EXCEL_COM_SCRIPT.contains("$targetRange.SpecialCells($cellType, 1)"));
        assert!(EXCEL_COM_SCRIPT.contains("$numCells.ShrinkToFit = $true"));
        assert!(EXCEL_COM_SCRIPT.contains("$ps.PrintArea = $printAreaAddr"));
        assert!(EXCEL_COM_SCRIPT.contains("$ws.ExportAsFixedFormat(0, $outPdf, 0, $false, $false)"));
        assert!(EXCEL_COM_SCRIPT.contains("$ps.PaperSize -ne 9"));
        assert!(EXCEL_COM_SCRIPT.contains("Microsoft Print to PDF"));
    }
}
