import { BLOCKED, KINDS } from './audit-review.js';

const DOC_TYPE_LABELS = { van_ban_di: 'Văn bản đi', tu_phap_ho_tich: 'Tư pháp hộ tịch' };
const notes = {...BLOCKED, locked: 'Bị khóa'};
const localTime = new Intl.DateTimeFormat('en-GB', {
  timeZone: 'Asia/Ho_Chi_Minh', hourCycle: 'h23',
  year: 'numeric', month: '2-digit', day: '2-digit',
  hour: '2-digit', minute: '2-digit', second: '2-digit'
});

function timestamp(date) {
  return Object.fromEntries(localTime.formatToParts(date).map(({type, value}) => [type, value]));
}

function warning(tab) {
  // Read errors can contain credentials, API responses or internal paths.
  const reason = tab.status === 'error' ? 'Không thể kiểm tra dữ liệu trong tab.'
    : ['Dữ liệu vượt phạm vi kiểm tra.', 'Có dữ liệu sau dòng 100.000.'].includes(tab.reason)
      ? tab.reason : 'Tab bị bỏ qua khi quét.';
  return {tab: tab.name, address: '', column: '', value: '', reason, note: 'Cần kiểm tra lại tab'};
}

export function buildIssueReport(scan, now = new Date()) {
  if (!scan?.rows?.length || scan.cancelled || !scan.columns?.length) {
    throw Error('Hãy hoàn tất quét lỗi trước khi tạo báo cáo.');
  }
  const created = timestamp(now);
  const time = timestamp(scan.scannedAt ? new Date(scan.scannedAt) : now);
  const title = `Report ${created.year}-${created.month}-${created.day} ${created.hour}-${created.minute}-${created.second}`;
  const rows = [];
  let checked = 0, empty = 0, unavailable = 0;
  for (const tab of scan.rows) {
    if (!/^\d/.test(tab.name)) continue;
    if (tab.status === 'error' || tab.status === 'skipped') {
      unavailable++;
      rows.push(warning(tab));
      continue;
    }
    checked++;
    if (tab.status === 'empty') empty++;
    for (const issue of tab.issues || []) {
      const sample = String(issue.fullValue ?? issue.sample ?? '');
      rows.push({
        tab: tab.name, address: issue.address, column: issue.kind === 'F' ? 'Tờ số / Trang số' : KINDS[issue.kind][0],
        value: sample.trim() ? sample : '(trống)', reason: issue.reason, note: [notes[issue.blocked], issue.suggestion && 'Gợi ý: ' + issue.suggestion].filter(Boolean).join(' · ')
      });
    }
  }
  let scopeLabel = 'Tất cả tab hiển thị có tên bắt đầu bằng số';
  if (scan.scope === 'current') scopeLabel = 'Tab hiện tại ' + scan.rows[0].name;
  if (scan.scope === 'tabs') scopeLabel = scan.rows.length + ' tab đã chọn';
  if (scan.scope === 'range') scopeLabel = `Từ tab ${scan.fromName} đến tab ${scan.toName}`;
  const summary = [
    `Quét lúc ${time.hour}:${time.minute}:${time.second} ngày ${time.day}/${time.month}/${time.year} (giờ Việt Nam)`,
    scopeLabel,
    DOC_TYPE_LABELS[scan.docType],
    (scan.detailed ? 'Chuyên sâu · Cột ' : 'Cột ') + scan.columns.join(', '),
    `Đã kiểm tra ${checked} tab` + (empty ? ` (${empty} tab không có hồ sơ)` : ''),
    `${rows.length - unavailable} lỗi`,
    `${unavailable} tab chưa kiểm tra được`
  ].filter(Boolean).join(' · ');
  return {title, summary, rows};
}
