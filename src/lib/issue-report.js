const DOC_TYPE_LABELS = Object.freeze({
  auto: 'Tự động nhận diện',
  tu_phap_ho_tich: 'Tư pháp – Hộ tịch',
  van_ban_di: 'Văn bản đi',
});

const SEVERITY_LABELS = Object.freeze({
  critical: 'Nghiêm trọng',
  error: 'Lỗi',
  warning: 'Cảnh báo',
});

const localTime = new Intl.DateTimeFormat('en-GB', {
  timeZone: 'Asia/Ho_Chi_Minh',
  hourCycle: 'h23',
  year: 'numeric',
  month: '2-digit',
  day: '2-digit',
  hour: '2-digit',
  minute: '2-digit',
  second: '2-digit',
});

function timestampParts(date) {
  return Object.fromEntries(localTime.formatToParts(date).map(({ type, value }) => [type, value]));
}

function csvCell(value) {
  const s = String(value ?? '');
  return /[",\r\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
}

/**
 * Tạo báo cáo lỗi rà soát mục lục chuẩn (giờ Việt Nam) kèm helper xuất văn bản/CSV.
 */
export function buildAuditIssueReport(results, meta = {}, now = new Date()) {
  const list = Array.isArray(results) ? results : [];
  if (!list.length) {
    throw Error('Hãy hoàn tất quét lỗi trước khi xuất báo cáo.');
  }
  const time = timestampParts(now instanceof Date ? now : new Date(now));
  const title = `Bao cao loi muc luc ${time.year}-${time.month}-${time.day} ${time.hour}-${time.minute}-${time.second}`;
  const docTypeLabel = DOC_TYPE_LABELS[meta.docType] || DOC_TYPE_LABELS.auto;
  const rows = [];
  let checkedTabs = 0;
  let skippedTabs = 0;

  for (const res of list) {
    if (!res) continue;
    if (res.skipped) {
      skippedTabs++;
      rows.push({
        tab: res.sheetName || '',
        address: '',
        category: 'Bỏ qua',
        severity: 'Cảnh báo',
        value: '',
        reason: res.skipReason || 'Tab bị bỏ qua khi quét.',
        suggestion: '',
      });
      continue;
    }
    checkedTabs++;
    const issues = Array.isArray(res.activeIssues) ? res.activeIssues : Array.isArray(res.issues) ? res.issues : [];
    for (const issue of issues) {
      const sample = String(issue.sample ?? '');
      rows.push({
        tab: res.sheetName || '',
        address: issue.address || '',
        category: issue.category || '',
        severity: SEVERITY_LABELS[issue.severity] || 'Lỗi',
        value: sample.trim() ? sample : '(trống)',
        reason: issue.message || '',
        suggestion: issue.suggestion ? String(issue.suggestion) : '',
      });
    }
  }

  const issueCount = rows.filter((r) => r.category !== 'Bỏ qua').length;
  const columnsLabel = Array.isArray(meta.columns) && meta.columns.length ? meta.columns.join(', ') : 'A–H';
  const summaryParts = [
    `Quét lúc ${time.hour}:${time.minute}:${time.second} ngày ${time.day}/${time.month}/${time.year} (giờ VN)`,
    meta.scopeLabel || `${checkedTabs} tab`,
    meta.detailed ? `Chuyên sâu (${docTypeLabel}) · Cột ${columnsLabel}` : `Cột ${columnsLabel}`,
    `${checkedTabs} tab đã quét`,
    `${issueCount} lỗi`,
  ];
  if (skippedTabs) summaryParts.push(`${skippedTabs} tab bỏ qua`);

  return {
    title,
    summary: summaryParts.join(' · '),
    checkedTabs,
    skippedTabs,
    issueCount,
    rows,
  };
}

/** Định dạng báo cáo lỗi sang văn bản dễ đọc để sao chép dán vào ghi chú/tin nhắn. */
export function formatIssueReportText(report) {
  if (!report) return '';
  const lines = [report.title, report.summary, ''];
  if (!report.rows.length) {
    lines.push('Không phát hiện lỗi nào.');
    return lines.join('\n');
  }
  let currentTab = null;
  for (const row of report.rows) {
    if (row.tab !== currentTab) {
      currentTab = row.tab;
      lines.push(`[Tab: ${currentTab}]`);
    }
    const loc = row.address ? `${row.address} ` : '';
    const sug = row.suggestion ? ` (Gợi ý: ${row.suggestion})` : '';
    lines.push(`- ${loc}[${row.severity} · ${row.category}] ${row.reason}${sug} — Giá trị: ${row.value}`);
  }
  return lines.join('\n');
}

/** Định dạng báo cáo lỗi sang CSV (kèm BOM UTF-8) để mở trực tiếp trong Excel. */
export function formatIssueReportCsv(report) {
  const header = ['Tab', 'Ô', 'Mức độ', 'Loại lỗi', 'Giá trị', 'Chi tiết', 'Gợi ý'].map(csvCell).join(',');
  const lines = [header];
  for (const row of report?.rows || []) {
    lines.push(
      [row.tab, row.address, row.severity, row.category, row.value, row.reason, row.suggestion]
        .map(csvCell)
        .join(',')
    );
  }
  return '\uFEFF' + lines.join('\r\n');
}
